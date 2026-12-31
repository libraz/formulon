//
// Implementation of the pivot-cache reader pair. See
// pivot_cache_reader.h for the public contract.

#include "io/pivot_cache_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <deque>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/future_functions.h"
#include "io/ooxml_defs.h"
#include "io/pivot_attr_names.h"
#include "io/pivot_built_defaults.h"
#include "io/xml_utils.h"
#include "io/xsd_double.h"
#include "parser/formula_prefix.h"
#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/xsd_bool.h"
#include "value.h"

namespace formulon::io {
namespace {

/// Decodes one value-bearing element (`<s>`, `<n>`, `<b>`, `<m>`, `<e>`)
/// into a `Value`. Used both for `<sharedItems>` children and for
/// inline-typed `<r>` cells in the records part. Text payloads are
/// appended into the caller-supplied `text_storage` (a deque for
/// pointer-stability across appends) and `Value::text` aliases that
/// entry. Returns `kIoSheetCorrupt` for malformed numeric / boolean
/// bodies. `*is_date` is set when a `<d>` decoded to a serial.
Expected<Value, Error> DecodeTypedValue(const pugi::xml_node& node, std::deque<std::string>& text_storage,
                                        bool* is_date, bool date1904) {
  *is_date = false;
  const std::string_view name = node.name();
  if (name == "s") {
    text_storage.emplace_back(node.attribute("v").as_string());
    return Value::text(text_storage.back());
  }
  if (name == "n") {
    std::string_view raw = node.attribute("v").as_string();
    double num = 0.0;
    if (!parse_xsd_double(raw, &num)) {
      std::string ctx("context=pivot_cache_reader v=");
      ctx.append(raw);
      return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivot cache: <n v=...> not a number", std::move(ctx));
    }
    return Value::number(num);
  }
  if (name == "b") {
    std::string_view raw = node.attribute("v").as_string();
    const std::optional<bool> flag = raw.empty() ? std::optional<bool>(false) : parse_xsd_bool(raw);
    if (!flag) {
      std::string ctx("context=pivot_cache_reader v=");
      ctx.append(raw);
      return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivot cache: <b v=...> must be 0 or 1", std::move(ctx));
    }
    return Value::boolean(*flag);
  }
  if (name == "d") {
    // `<d v="YYYY-MM-DDThh:mm:ss">` is a typed date item. Resolve the
    // ISO 8601 body to an Excel serial so the value participates in date
    // arithmetic like any other number. A non-conforming body that does
    // not parse degrades to text rather than failing the whole cache;
    // the important invariant is that a `<d>` always consumes a field
    // slot (see `IsTypedValueElement`) so record/field columns stay
    // aligned.
    std::string_view raw = node.attribute("v").as_string();
    if (const std::optional<double> serial = pivot::group_date_serial(raw, date1904); serial.has_value()) {
      *is_date = true;
      return Value::number(*serial);
    }
    text_storage.emplace_back(raw);
    return Value::text(text_storage.back());
  }
  if (name == "m") {
    return Value::blank();
  }
  if (name == "e") {
    return Value::error(error_from_display_name(node.attribute("v").as_string()).value_or(ErrorCode::Value));
  }
  // Sentinel: caller must check `is_typed_value_node` before calling.
  return make_error(FormulonErrorCode::kIoSheetCorrupt, "pivot cache: unexpected child element",
                    std::string("context=pivot_cache_reader element=").append(name));
}

/// True if `name` is one of the inline-typed value elements that
/// `DecodeTypedValue` understands (`<s>`, `<n>`, `<b>`, `<d>`, `<m>`,
/// `<e>`). Used to gate decoding and, critically, to decide which
/// children consume a field slot in the records part: a typed `<d>`
/// date item must advance the field index exactly like `<n>`, otherwise
/// every subsequent column shifts by one.
bool IsTypedValueElement(std::string_view name) {
  return name == "s" || name == "n" || name == "b" || name == "d" || name == "m" || name == "e";
}

/// Reads the numeric / date range + content hint attributes from a
/// `<sharedItems>` element into `out`. A malformed boolean hint reads as its
/// schema default; the bound attributes (`minValue`/`maxValue`/`minDate`/
/// `maxDate`) record both presence and the raw string body so the writer
/// re-emits exactly what was read. `out->present` is set when any hint
/// attribute was found, gating the writer's legacy placeholder fallback.
void ReadSharedItemsHints(const pugi::xml_node& items, pivot::SharedItemsHints* out) {
  bool any = false;
  const auto read_flag = [&](const char* attr, bool schema_default, bool* dst, bool* has) {
    if (pugi::xml_attribute a = items.attribute(attr); a) {
      *dst = read_xsd_bool(a, schema_default);
      *has = true;
      any = true;
    }
  };
  read_flag("containsNumber", false, &out->contains_number, &out->has_contains_number);
  read_flag("containsInteger", false, &out->contains_integer, &out->has_contains_integer);
  read_flag("containsDate", false, &out->contains_date, &out->has_contains_date);
  read_flag("containsString", true, &out->contains_string, &out->has_contains_string);
  read_flag("containsBlank", false, &out->contains_blank, &out->has_contains_blank);
  read_flag("containsSemiMixedTypes", true, &out->contains_semi_mixed, &out->has_contains_semi_mixed);
  read_flag("containsNonDate", true, &out->contains_non_date, &out->has_contains_non_date);
  read_flag("containsMixedTypes", false, &out->contains_mixed_types, &out->has_contains_mixed_types);
  read_flag("longText", false, &out->long_text, &out->has_long_text);
  const auto read_str = [&](const char* attr, bool* present, std::string* dst) {
    if (pugi::xml_attribute a = items.attribute(attr); a) {
      *present = true;
      dst->assign(a.as_string());
      any = true;
    }
  };
  read_str("minValue", &out->has_min_value, &out->min_value);
  read_str("maxValue", &out->has_max_value, &out->max_value);
  read_str("minDate", &out->has_min_date, &out->min_date);
  read_str("maxDate", &out->has_max_date, &out->max_date);
  capture_unknown_attrs(
      items,
      {"containsNumber", "containsInteger", "containsDate", "containsString", "containsBlank", "containsSemiMixedTypes",
       "containsNonDate", "containsMixedTypes", "minValue", "maxValue", "minDate", "maxDate", "count", "longText"},
      out->extra_attrs);
  out->present = any || !out->extra_attrs.empty();
}

/// Decodes `<fieldGroup>`. Text group items are appended to `text_storage`.
Expected<pivot::FieldGroup, Error> ReadFieldGroup(const pugi::xml_node& node, std::deque<std::string>& text_storage,
                                                  bool date1904) {
  pivot::FieldGroup group;
  group.par = parse_xml_u32_attr_strict(node.attribute("par"));
  group.base = parse_xml_u32_attr_strict(node.attribute("base"));
  capture_unknown_attrs(node, {"par", "base"}, group.extra_attrs);
  if (pugi::xml_node range = node.child("rangePr"); range) {
    group.kind = pivot::GroupKind::Range;
    pivot::RangeGroup& r = group.range;
    r.by = enum_from_name(kPivotGroupByNames, range.attribute("groupBy").as_string(), pivot::GroupBy::Range);
    r.auto_start = read_xsd_bool(range, "autoStart", true);
    r.auto_end = read_xsd_bool(range, "autoEnd", true);
    r.start_num = attr_f64(range, "startNum", 0.0);
    r.end_num = attr_f64(range, "endNum", 0.0);
    r.interval = attr_f64(range, "groupInterval", 1.0);
    if (r.by == pivot::GroupBy::Days) {
      r.interval = pivot::load_day_interval(r.interval);
    }
    const pugi::xml_attribute start_date = range.attribute("startDate");
    const pugi::xml_attribute end_date = range.attribute("endDate");
    r.is_date = start_date || end_date;
    r.start_date = start_date.as_string();
    r.end_date = end_date.as_string();
    // A date period with no usable bound is not a grouping Excel opens.
    if (r.by != pivot::GroupBy::Range && !pivot::group_date_serial(r.start_date, date1904).has_value() &&
        !pivot::group_date_serial(r.end_date, date1904).has_value()) {
      return make_error(FormulonErrorCode::kIoSheetCorrupt, "date group has no usable bounds");
    }
  } else if (pugi::xml_node discrete = node.child("discretePr"); discrete) {
    group.kind = pivot::GroupKind::Discrete;
    for (pugi::xml_node x = discrete.child("x"); x; x = x.next_sibling("x")) {
      group.discrete_map.push_back(attr_u32(x, "v"));
    }
  }
  for (pugi::xml_node child : node.child("groupItems").children()) {
    if (!IsTypedValueElement(child.name())) {
      continue;
    }
    bool is_date = false;
    ASSIGN_OR_RETURN(auto val_or, DecodeTypedValue(child, text_storage, &is_date, date1904));
    group.group_items.push_back(val_or);
    group.group_item_is_date.push_back(is_date);
  }
  return group;
}

/// Decodes `<pivotArea>` of a calculated item; attributes and children the
/// model has no member for are kept verbatim.
pivot::PivotArea ReadPivotArea(const pugi::xml_node& node) {
  pivot::PivotArea area;
  if (pugi::xml_attribute a = node.attribute("cacheIndex"); a) {
    area.cache_index = read_xsd_bool(a, false);
  }
  if (pugi::xml_attribute a = node.attribute("outline"); a) {
    area.outline = read_xsd_bool(a, true);
  }
  area.field_position = parse_xml_u32_attr_strict(node.attribute("fieldPosition"));
  capture_unknown_attrs(node, {"cacheIndex", "outline", "fieldPosition"}, area.extra_attrs);
  for (pugi::xml_node ref = node.child("references").child("reference"); ref; ref = ref.next_sibling("reference")) {
    pivot::PivotAreaReference r;
    r.field = parse_xml_u32_attr_strict(ref.attribute("field"));
    for (pugi::xml_node x = ref.child("x"); x; x = x.next_sibling("x")) {
      r.items.push_back(attr_u32(x, "v"));
    }
    capture_unknown_attrs(ref, {"field", "count"}, r.extra_attrs);
    capture_unknown_children(ref, {"x"}, r.extra_children_xml);
    area.references.push_back(std::move(r));
  }
  capture_unknown_children(node, {"references"}, area.extra_children_xml);
  return area;
}

/// The `formula` attribute of a calculated field or item, without the storage prefix of a later function.
std::string CalculatedFormula(const pugi::xml_node& node) {
  return parser::strip_storage_prefixes(attr_text(node, "formula"), &stored_prefix_strips_on_read,
                                        &stored_call_is_builtin);
}

/// Decodes one `<calculatedItem>`.
pivot::PivotCalculatedItem ReadCalculatedItem(const pugi::xml_node& node) {
  pivot::PivotCalculatedItem item;
  item.formula = CalculatedFormula(node);
  item.has_area = static_cast<bool>(node.child("pivotArea"));
  item.area = ReadPivotArea(node.child("pivotArea"));
  if (const std::optional<std::uint32_t> field = parse_xml_u32_attr_strict(node.attribute("field")); field) {
    item.cache_field_index = *field;
    item.has_field_attr = true;
  } else if (!item.area.references.empty() && item.area.references.front().field.has_value()) {
    item.cache_field_index = *item.area.references.front().field;
  }
  capture_unknown_children(node, {"pivotArea"}, item.extra_children_xml);
  return item;
}

}  // namespace

Expected<pivot::PivotCache, Error> read_pivot_cache_definition(const std::vector<std::uint8_t>& definition_bytes,
                                                               bool date1904) {
  pugi::xml_document doc;
  RETURN_IF_ERROR(
      load_xml_part(doc, definition_bytes, "pivot_cache_reader", "pivotCacheDefinition*.xml", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("pivotCacheDefinition");
  if (!root) {
    return make_error(FormulonErrorCode::kIoContentTypeInvalid,
                      "pivotCacheDefinition*.xml: missing <pivotCacheDefinition> root", "context=pivot_cache_reader");
  }

  pivot::PivotCache cache;

  // Preserve unmodelled root attributes (`refreshedBy`, `refreshedDate`,
  // `refreshOnLoad`, `createdVersion`, ...) for verbatim round-trip. `r:id`
  // and `recordCount` are written from the structured state; namespace
  // declarations are skipped by the capture helper.
  capture_unknown_attrs(root, {"r:id", "recordCount", "saveData", "missingItemsLimit", "refreshOnLoad"},
                        cache.mutable_passthrough_attrs());
  cache.set_save_data(read_xsd_bool(root, "saveData", true));
  if (!cache.save_data()) {
    cache.set_unsaved_record_count(parse_xml_u32_attr_strict(root.attribute("recordCount")));
  }
  cache.set_missing_items_limit(parse_xml_u32_attr_strict(root.attribute("missingItemsLimit")));
  if (root.attribute("refreshOnLoad")) {
    cache.set_refresh_on_load(read_xsd_bool(root, "refreshOnLoad", false));
  }

  if (pugi::xml_node src = root.child("cacheSource"); src) {
    // type defaults to "worksheet"; any other value ("external",
    // "consolidation", "scenario") is kept and written back as read, with the
    // children that describe it, and refresh refuses it.
    capture_unknown_attrs(src, {}, cache.mutable_cache_source_attrs());
    capture_unknown_children(src, {"worksheetSource"}, cache.mutable_cache_source_children_xml());
    // Capture the `<worksheetSource>` child so Excel's Refresh can locate
    // the source range / defined name after a round trip; dropping it
    // makes Refresh fail or repoint to the wrong range.
    if (pugi::xml_node ws = src.child("worksheetSource"); ws) {
      pivot::WorksheetSource& wsrc = cache.mutable_worksheet_source();
      wsrc.present = true;
      if (pugi::xml_attribute a = ws.attribute("ref"); a) {
        wsrc.ref = a.value();
      }
      if (pugi::xml_attribute a = ws.attribute("sheet"); a) {
        wsrc.sheet = a.value();
      }
      if (pugi::xml_attribute a = ws.attribute("name"); a) {
        wsrc.name = a.value();
      }
    }
  }

  pugi::xml_node fields = root.child("cacheFields");
  if (fields) {
    for (pugi::xml_node f = fields.child("cacheField"); f; f = f.next_sibling("cacheField")) {
      pivot::PivotCacheField field;
      if (pugi::xml_attribute name_attr = f.attribute("name"); name_attr) {
        field.name = name_attr.value();
      }
      // `databaseField` defaults to true; `databaseField="0"` marks a
      // grouping-derived field that carries no per-record cell.
      field.is_database_field = read_xsd_bool(f, "databaseField", true);
      if (pugi::xml_attribute caption = f.attribute("caption"); caption) {
        field.caption = caption.value();
      }
      field.num_fmt_id = parse_xml_u32_attr_strict(f.attribute("numFmtId"));
      if (f.attribute("formula")) {
        field.formula = CalculatedFormula(f);
      }
      capture_unknown_attrs(f, {"name", "caption", "databaseField", "numFmtId", "formula"}, field.extra_attrs);
      capture_unknown_children(f, {"sharedItems", "fieldGroup"}, field.trailing_children_xml);
      if (pugi::xml_node group = f.child("fieldGroup"); group) {
        ASSIGN_OR_RETURN(auto group_or, ReadFieldGroup(group, cache.mutable_text_storage(), date1904));
        field.field_group = std::move(group_or);
      }

      // Walk `<sharedItems>` children. Any typed value child marks this
      // as a discrete (shared) field; absence of children leaves
      // `shared_items` empty so the records part is read as inline values.
      if (pugi::xml_node items = f.child("sharedItems"); items) {
        // Capture the numeric / date range + grouping hint attributes so
        // Excel's Refresh keeps its grouping boundaries; dropping them
        // loses grouping hints and can mis-bucket grouped fields.
        ReadSharedItemsHints(items, &field.shared_items_hints);
        for (pugi::xml_node child = items.first_child(); child; child = child.next_sibling()) {
          const std::string_view child_name = child.name();
          if (!IsTypedValueElement(child_name)) {
            continue;
          }
          bool is_date = false;
          ASSIGN_OR_RETURN(auto val_or, DecodeTypedValue(child, cache.mutable_text_storage(), &is_date, date1904));
          field.shared_items.push_back(val_or);
          field.shared_item_is_date.push_back(is_date);
          field.shared_item_is_calculated.push_back(read_xsd_bool(child, "f", false));
          field.shared_item_is_missing.push_back(read_xsd_bool(child, "u", false));
        }
      }
      cache.mutable_fields().push_back(std::move(field));
    }
  }
  // Children after `<cacheFields>` split around `<calculatedItems>` at its
  // schema position so each keeps its relative order on write.
  bool past_calculated_items = false;
  for (pugi::xml_node child = fields ? fields.next_sibling() : root.first_child(); child;
       child = child.next_sibling()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    const std::string_view name = child.name();
    if (name == "cacheSource" || name == "cacheFields") {
      continue;
    }
    if (name == "calculatedItems") {
      past_calculated_items = true;
      for (pugi::xml_node item = child.child("calculatedItem"); item; item = item.next_sibling("calculatedItem")) {
        cache.mutable_calculated_items().push_back(ReadCalculatedItem(item));
      }
    } else if (name == "calculatedMembers" || name == "dimensions" || name == "measureGroups" || name == "maps" ||
               name == "extLst") {
      past_calculated_items = true;
      // dataSourceClean is session state: every load starts clean, and the writers add it from that.
      if (name == "extLst") {
        for (pugi::xml_node ext = child.child("ext"); ext;) {
          const pugi::xml_node next = ext.next_sibling("ext");
          if (std::string_view(ext.attribute("uri").as_string()) == kDataSourceCleanUri) {
            child.remove_child(ext);
          }
          ext = next;
        }
        if (!child.first_child()) {
          continue;
        }
      }
      append_raw_xml(cache.mutable_trailing_children_after_calculated_xml(), child);
    } else {
      append_raw_xml(past_calculated_items ? cache.mutable_trailing_children_after_calculated_xml()
                                           : cache.mutable_trailing_children_xml(),
                     child);
    }
  }

  // `invalid` without rich records marks the saved records invalid: none are held and the count read is kept.
  if (read_xsd_bool(root, "invalid", false) && !cache_has_rich_records(cache)) {
    std::vector<std::pair<std::string, std::string>>& attrs = cache.mutable_passthrough_attrs();
    attrs.erase(std::remove_if(attrs.begin(), attrs.end(), [](const auto& a) { return a.first == "invalid"; }),
                attrs.end());
    cache.set_records_invalid(true);
    cache.set_unsaved_record_count(parse_xml_u32_attr_strict(root.attribute("recordCount")));
  }
  return cache;
}

Expected<void, Error> read_pivot_cache_records(std::vector<std::uint8_t> records_bytes, pivot::PivotCache& cache,
                                               std::uint64_t max_record_cells, bool date1904) {
  // The records of an invalid cache are not the cache; Excel saves it without them.
  if (cache.records_invalid()) {
    return Expected<void, Error>::Ok();
  }
  // `doc` is a body local and `records_bytes` a parameter, so the buffer
  // the DOM aliases is destroyed after the DOM that points into it.
  pugi::xml_document doc;
  RETURN_IF_ERROR(
      load_xml_part_inplace(doc, records_bytes, "pivot_cache_reader", "pivotCacheRecords*.xml", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("pivotCacheRecords");
  if (!root) {
    return make_error(FormulonErrorCode::kIoContentTypeInvalid,
                      "pivotCacheRecords*.xml: missing <pivotCacheRecords> root", "context=pivot_cache_reader");
  }

  const std::size_t field_count = cache.fields().size();
  // Only database fields carry a per-record cell (`<x>` / typed value);
  // grouping-derived fields (`databaseField="0"`) are computed from a base
  // field and have no cell. Map the j-th record child onto the position of
  // the j-th database field so record cells stay index-aligned with
  // `cache.fields()` (group-field slots remain blank).
  std::vector<std::size_t> db_positions;
  for (std::size_t i = 0; i < field_count; ++i) {
    if (cache.fields()[i].is_database_field) {
      db_positions.push_back(i);
    }
  }
  std::vector<pivot::PivotCacheRecord>& records = cache.mutable_records();
  // Each `<r>` costs one slot per field however few children it carries, so
  // the slots are charged before the record is allocated.
  ResourceBudget slots(max_record_cells, "pivot_cache_record_cells");

  for (pugi::xml_node r = root.child("r"); r; r = r.next_sibling("r")) {
    RETURN_IF_ERROR(slots.consume(1U + field_count));
    pivot::PivotCacheRecord record;
    // Pre-fill every field slot with an inline blank; database-field slots
    // are overwritten as the record's children are consumed.
    record.cells.assign(field_count, Value::blank());
    record.cell_is_index.assign(field_count, false);

    std::size_t db_idx = 0;
    for (pugi::xml_node child = r.first_child(); child; child = child.next_sibling()) {
      // Forward compatibility: silently ignore any extra children once we
      // have already populated one cell per database field.
      if (db_idx >= db_positions.size()) {
        break;
      }
      const std::string_view child_name = child.name();
      const std::size_t field_pos = db_positions[db_idx];
      if (child_name == "x") {
        // `<x v="N">` indexes the matching field's shared_items; the cell
        // stores the index as a Number and `pivot::cell_value` resolves it.
        // An index past the shared items is kept: Excel opens the book and
        // refuses only a re-layout. A `v` that does not read as an unsigned
        // index leaves the cell Blank, and Excel drops the whole record.
        const pugi::xml_attribute v = child.attribute("v");
        const std::optional<std::uint32_t> index = parse_xml_u32_attr_strict(v);
        record.cells[field_pos] = index.has_value() ? Value::number(static_cast<double>(*index)) : Value::blank();
        if (!index.has_value() || std::string_view(v.value()) != std::to_string(*index)) {
          pivot::PivotIndexText spelled;
          spelled.field = field_pos;
          if (v) {
            spelled.text = std::string(v.value());
          }
          spelled.index = index;
          record.index_texts.push_back(std::move(spelled));
        }
        record.cell_is_index[field_pos] = true;
        ++db_idx;
        continue;
      }
      if (IsTypedValueElement(child_name)) {
        bool is_date = false;
        ASSIGN_OR_RETURN(auto val_or, DecodeTypedValue(child, cache.mutable_text_storage(), &is_date, date1904));
        record.cells[field_pos] = val_or;
        record.cell_is_index[field_pos] = false;
        if (is_date) {
          record.cell_is_date.resize(field_count, false);
          record.cell_is_date[field_pos] = true;
        }
        ++db_idx;
        continue;
      }
      // Unknown element: skip without consuming a field slot. This keeps
      // the record-vs-field alignment honest in the face of forward-
      // compat additions Excel might emit.
    }
    records.push_back(std::move(record));
  }

  return Expected<void, Error>::Ok();
}

void keep_unread_pivot_cache_records(const std::vector<std::uint8_t>& definition_bytes, std::string records_xml,
                                     pivot::PivotCache& cache) {
  cache.mutable_records().clear();
  cache.set_records_invalid(true);
  // The definition was read once already, so it loads again.
  pugi::xml_document doc;
  if (load_xml_part(doc, definition_bytes, "pivot_cache_reader", "pivotCacheDefinition*.xml", kNsSpreadsheetMl)) {
    cache.set_unsaved_record_count(
        parse_xml_u32_attr_strict(doc.child("pivotCacheDefinition").attribute("recordCount")));
  }
  cache.set_unread_records_xml(std::move(records_xml));
}

}  // namespace formulon::io
