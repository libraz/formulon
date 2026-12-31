//
// Implementation of the pivot-cache writer pair. See
// pivot_cache_writer.h for the public contract; see
// pivot_cache_reader.cpp for the symmetric grammar definition.

#include "io/pivot_cache_writer.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "excel_profile.h"
#include "io/future_functions.h"
#include "io/ooxml_defs.h"
#include "io/pivot_attr_names.h"
#include "io/pivot_built_defaults.h"
#include "io/xml_utils.h"
#include "parser/formula_prefix.h"
#include "pivot/date_serial.h"
#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_names.h"
#include "pivot/pivot_table.h"
#include "pivot/record_access.h"
#include "pivot/shared_items_hints.h"
#include "pivot/value_order.h"
#include "utils/fnv1a.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "value.h"

namespace formulon::io {
namespace {

/// The element a cache value is written as. The values are also the tags `pivot_cache_records_fingerprint` hashes.
enum class PivotRecordCellKind : std::uint8_t {
  kMissing,    ///< `<m/>`
  kIndexText,  ///< `<x v="..."/>` in the spelling read
  kIndexBare,  ///< `<x/>`, read without `v`
  kIndexInt,   ///< `<x v="N"/>`
  kDate,       ///< `<d>`
  kText,       ///< `<s>`
  kNumber,     ///< `<n>`
  kBool,       ///< `<b>`
  kError,      ///< `<e>`
};

/// The element an inline-typed value is written as: `<d>` for a number `as_date` marks as a valid date serial of the
/// workbook's date system, else by the value's kind. Mirrors `DecodeTypedValue` in `pivot_cache_reader.cpp`; a blank
/// and the kinds a well-formed cache never holds (array, reference, lambda) are `<m/>`.
PivotRecordCellKind InlineKind(const Value& v, bool as_date, bool date1904) {
  if (as_date && v.is_number() && pivot::is_valid_date_serial(v.as_number(), date1904)) {
    return PivotRecordCellKind::kDate;
  }
  if (v.is_text()) {
    return PivotRecordCellKind::kText;
  }
  if (v.is_number()) {
    return PivotRecordCellKind::kNumber;
  }
  if (v.is_boolean()) {
    return PivotRecordCellKind::kBool;
  }
  if (v.is_error()) {
    return PivotRecordCellKind::kError;
  }
  return PivotRecordCellKind::kMissing;
}

/// Emits `v` as the inline element `kind` names; `kind` is `InlineKind` of `v`.
void AppendInlineKind(std::string& out, const Value& v, PivotRecordCellKind kind, bool date1904) {
  switch (kind) {
    case PivotRecordCellKind::kDate:
      out.append("<d");
      append_xml_attr(out, "v", pivot::group_date_iso(v.as_number(), date1904));
      out.append("/>");
      return;
    case PivotRecordCellKind::kText:
      out.append("<s");
      append_xml_attr(out, "v", v.as_text());
      out.append("/>");
      return;
    case PivotRecordCellKind::kNumber:
      // Shared with the sheet writer so a value is spelled the same way wherever it lands in the package. NaN and
      // infinities never reach here: the reader rejects non-numeric `<n v=...>` payloads.
      out.append("<n");
      append_xml_attr_number(out, "v", v.as_number());
      out.append("/>");
      return;
    case PivotRecordCellKind::kBool:
      out.append("<b");
      emit_xsd_bool_attr(out, "v", v.as_boolean());
      out.append("/>");
      return;
    case PivotRecordCellKind::kError:
      out.append("<e");
      append_xml_attr(out, "v", display_name(v.as_error()));
      out.append("/>");
      return;
    default:
      out.append("<m/>");
      return;
  }
}

/// Emits one of `<d>`, `<s>`, `<n>`, `<b>`, `<e>`, `<m/>` for the given value (see `InlineKind`).
void AppendInlineTypedValue(std::string& out, const Value& v, bool as_date, bool date1904) {
  AppendInlineKind(out, v, InlineKind(v, as_date, date1904), date1904);
}

/// `AppendInlineTypedValue` for a shared item, adding `u="1"` to one a
/// refresh kept although the source no longer holds it and `f="1"` to a
/// calculated one.
void AppendSharedItem(std::string& out, const Value& v, bool as_date, bool missing, bool calculated, bool date1904) {
  AppendInlineTypedValue(out, v, as_date, date1904);
  if (!strings::ends_with(out, "/>")) {
    return;
  }
  if (missing) {
    out.insert(out.size() - 2U, " u=\"1\"");
  }
  // Excel writes `f` on any item kind it marks calculated.
  if (calculated) {
    out.insert(out.size() - 2U, " f=\"1\"");
  }
}

/// A hand-built shared-items index outside `<x v>`'s unsigned 32-bit range writes the nearest bound, and a fractional
/// one its integral part, so the bytes stay well-formed.
long long ClampedIndex(double raw) {
  if (!(raw > 0.0)) {
    return 0;
  }
  return raw >= static_cast<double>(UINT32_MAX) ? static_cast<long long>(UINT32_MAX) : static_cast<long long>(raw);
}

/// The element record cell `i` is written as; the one per-cell decision `write_pivot_cache_records` and
/// `pivot_cache_records_fingerprint` share.
PivotRecordCellKind ClassifyRecordCell(const pivot::PivotCache& cache, const pivot::PivotCacheRecord& record,
                                       std::size_t i, bool as_date, bool date1904) {
  // A missing trailing cell is `<m/>`, so every `<r>` has one child per database field; the reader pre-fills alike.
  if (i >= record.cells.size()) {
    return PivotRecordCellKind::kMissing;
  }
  if (pivot::cell_is_shared_index(record, cache.fields()[i], i)) {
    if (const pivot::PivotIndexText* spelled = pivot::live_index_text(record, i); spelled != nullptr) {
      return spelled->text.has_value() ? PivotRecordCellKind::kIndexText : PivotRecordCellKind::kIndexBare;
    }
    if (record.cells[i].is_number()) {
      return PivotRecordCellKind::kIndexInt;
    }
  }
  return InlineKind(record.cells[i], as_date, date1904);
}

/// Emits record cell `i` as the element `kind` names. A shared-items index cell keeps the spelling it was read with
/// while the cell still holds what that spelling read as (`<x v="..."/>`, or `<x/>` when it was read without `v`).
void AppendRecordCell(std::string& out, const pivot::PivotCacheRecord& record, std::size_t i, PivotRecordCellKind kind,
                      bool date1904) {
  switch (kind) {
    case PivotRecordCellKind::kMissing:
      out.append("<m/>");
      return;
    case PivotRecordCellKind::kIndexText:
      out.append("<x");
      append_xml_attr(out, "v", *pivot::live_index_text(record, i)->text);
      out.append("/>");
      return;
    case PivotRecordCellKind::kIndexBare:
      out.append("<x/>");
      return;
    case PivotRecordCellKind::kIndexInt:
      out.append("<x");
      append_xml_attr_int(out, "v", ClampedIndex(record.cells[i].as_number()));
      out.append("/>");
      return;
    default:
      AppendInlineKind(out, record.cells[i], kind, date1904);
      return;
  }
}

/// FNV-1a fed field by field; every variable-length payload is length-prefixed so adjacent entries cannot alias.
class Fnv1a64Stream {
 public:
  void byte(std::uint8_t b) {
    hash_ ^= b;
    hash_ *= kFnv1a64Prime;
  }
  void u64(std::uint64_t v) {
    for (int k = 0; k < 8; ++k) {
      byte(static_cast<std::uint8_t>(v >> (8 * k)));
    }
  }
  void text(std::string_view s) {
    u64(s.size());
    for (char c : s) {
      byte(static_cast<std::uint8_t>(c));
    }
  }
  std::uint64_t value() const { return hash_; }

 private:
  std::uint64_t hash_ = kFnv1a64OffsetBasis;
};

/// Emits the captured `<sharedItems>` content-hint / range attributes
/// verbatim (present stays present with its value, absent stays absent).
/// Emits nothing when no hints were captured; callers pick the fallback
/// placeholder for the range-typed / empty case. `longText` is left to
/// `CloseSharedItemsHints`, as Excel writes it after `count`.
void AppendSharedItemsHints(std::string& out, const pivot::SharedItemsHints& h) {
  if (h.has_contains_semi_mixed) {
    emit_xsd_bool_attr(out, "containsSemiMixedTypes", h.contains_semi_mixed);
  }
  if (h.has_contains_non_date) {
    emit_xsd_bool_attr(out, "containsNonDate", h.contains_non_date);
  }
  if (h.has_contains_date) {
    emit_xsd_bool_attr(out, "containsDate", h.contains_date);
  }
  if (h.has_contains_string) {
    emit_xsd_bool_attr(out, "containsString", h.contains_string);
  }
  if (h.has_contains_blank) {
    emit_xsd_bool_attr(out, "containsBlank", h.contains_blank);
  }
  if (h.has_contains_mixed_types) {
    emit_xsd_bool_attr(out, "containsMixedTypes", h.contains_mixed_types);
  }
  if (h.has_contains_number) {
    emit_xsd_bool_attr(out, "containsNumber", h.contains_number);
  }
  if (h.has_contains_integer) {
    emit_xsd_bool_attr(out, "containsInteger", h.contains_integer);
  }
  if (h.has_min_value && !h.min_value.empty()) {
    append_xml_attr(out, "minValue", h.min_value);
  }
  if (h.has_max_value && !h.max_value.empty()) {
    append_xml_attr(out, "maxValue", h.max_value);
  }
  if (h.has_min_date && !h.min_date.empty()) {
    append_xml_attr(out, "minDate", h.min_date);
  }
  if (h.has_max_date && !h.max_date.empty()) {
    append_xml_attr(out, "maxDate", h.max_date);
  }
  append_raw_attrs(out, h.extra_attrs);
}

/// Ends the `<sharedItems>` start tag: `count` when `count` is set, then `longText`, then `>` or `/>`.
void CloseSharedItemsHints(std::string& out, const pivot::SharedItemsHints& h, std::optional<std::size_t> count) {
  if (count.has_value()) {
    append_xml_attr_uint(out, "count", *count);
  }
  if (h.has_long_text) {
    emit_xsd_bool_attr(out, "longText", h.long_text);
  }
  out.append(count.has_value() ? ">" : "/>");
}

/// Sets a boolean content hint and its presence flag.
void SetHint(bool& flag, bool& has, bool value) {
  flag = value;
  has = true;
}

/// True when bit `i` of `flags` is set; a shorter vector reads as unset.
bool FlagAt(const std::vector<bool>& flags, std::size_t i) {
  return i < flags.size() && flags[i];
}

/// Fills `fp.asc_order` with the indices of `fp.items` in ascending `identity_less` order.
void SortItems(PivotCacheFieldWritePlan& fp) {
  const auto item_less = [&fp](std::uint32_t a, std::uint32_t b) {
    return pivot::identity_less(pivot::ItemIdentity{fp.items[a], FlagAt(fp.item_is_date, a)},
                                pivot::ItemIdentity{fp.items[b], FlagAt(fp.item_is_date, b)});
  };
  sorted_index_order(fp.asc_order, static_cast<std::uint32_t>(fp.items.size()), make_index_less(item_less));
}

/// True for a range group that buckets dates: one with ISO bounds, or one
/// grouping by a calendar unit.
bool IsDateRange(const pivot::FieldGroup& group) {
  return group.kind == pivot::GroupKind::Range && (group.range.is_date || group.range.by != pivot::GroupBy::Range);
}

/// True when some field of `cache` is a date range group over field `fi`.
bool IsDateGroupBase(const pivot::PivotCache& cache, std::size_t fi) {
  for (const pivot::PivotCacheField& f : cache.fields()) {
    if (f.field_group.has_value() && f.field_group->base == fi && IsDateRange(*f.field_group)) {
      return true;
    }
  }
  return false;
}

/// The hints Excel writes for an all-date field; not `present` when a record
/// holds anything but a non-negative number.
pivot::SharedItemsHints DateHints(const pivot::PivotCache& cache, std::size_t fi, bool date1904) {
  pivot::SharedItemsHints h;
  double lo = 0.0;
  double hi = 0.0;
  std::size_t count = 0;
  for (const pivot::PivotCacheRecord& record : cache.records()) {
    const Value v = pivot::cell_value(cache, record, fi);
    if (!v.is_number() || !std::isfinite(v.as_number()) || v.as_number() < 0.0) {
      return h;
    }
    lo = count == 0 ? v.as_number() : std::min(lo, v.as_number());
    hi = count == 0 ? v.as_number() : std::max(hi, v.as_number());
    ++count;
  }
  if (count == 0) {
    return h;
  }
  SetHint(h.contains_semi_mixed, h.has_contains_semi_mixed, false);
  SetHint(h.contains_non_date, h.has_contains_non_date, false);
  SetHint(h.contains_date, h.has_contains_date, true);
  SetHint(h.contains_string, h.has_contains_string, false);
  const pivot::GroupBounds bounds = pivot::auto_date_group_bounds(lo, hi, date1904);
  h.has_min_date = true;
  h.min_date = pivot::group_date_iso(bounds.start, date1904);
  h.has_max_date = true;
  h.max_date = pivot::group_date_iso(bounds.end, date1904);
  h.present = true;
  return h;
}

/// Emits `<fieldGroup>`. `base_hints` are the hints written for the base
/// field; a date range with no bounds of its own takes theirs, as Excel's
/// `startDate` / `endDate` repeat the base's `minDate` / `maxDate`.
void AppendFieldGroup(std::string& out, const pivot::FieldGroup& group, const pivot::SharedItemsHints* base_hints,
                      bool date1904) {
  out.append("<fieldGroup");
  if (group.par.has_value()) {
    append_xml_attr_uint(out, "par", *group.par);
  }
  if (group.base.has_value()) {
    append_xml_attr_uint(out, "base", *group.base);
  }
  append_raw_attrs(out, group.extra_attrs);
  if (group.kind == pivot::GroupKind::None && group.group_items.empty()) {
    out.append("/>");
    return;
  }
  out.push_back('>');
  if (group.kind == pivot::GroupKind::Range) {
    const pivot::RangeGroup& r = group.range;
    out.append("<rangePr");
    if (!r.auto_start) {
      emit_xsd_bool_attr(out, "autoStart", false);
    }
    if (!r.auto_end) {
      emit_xsd_bool_attr(out, "autoEnd", false);
    }
    if (r.by != pivot::GroupBy::Range) {
      append_xml_attr(out, "groupBy", enum_name(kPivotGroupByNames, r.by));
    }
    if (IsDateRange(group)) {
      const bool from_base = base_hints != nullptr && base_hints->has_min_date && base_hints->has_max_date;
      const std::string& start = r.start_date.empty() && from_base ? base_hints->min_date : r.start_date;
      const std::string& end = r.end_date.empty() && from_base ? base_hints->max_date : r.end_date;
      if (!start.empty()) {
        append_xml_attr(out, "startDate", start);
      }
      if (!end.empty()) {
        append_xml_attr(out, "endDate", end);
      }
    } else if (r.by == pivot::GroupBy::Range) {
      append_xml_attr_number(out, "startNum", r.start_num);
      append_xml_attr_number(out, "endNum", r.end_num);
    }
    if (r.interval != 1.0) {
      append_xml_attr_number(out, "groupInterval", r.interval);
    }
    out.append("/>");
  } else if (group.kind == pivot::GroupKind::Discrete) {
    append_xml_open_counted(out, "<discretePr", group.discrete_map.size());
    for (const std::uint32_t x : group.discrete_map) {
      out.append("<x");
      append_xml_attr_uint(out, "v", x);
      out.append("/>");
    }
    out.append("</discretePr>");
  }
  if (!group.group_items.empty()) {
    append_xml_open_counted(out, "<groupItems", group.group_items.size());
    for (std::size_t i = 0; i < group.group_items.size(); ++i) {
      AppendInlineTypedValue(out, group.group_items[i], FlagAt(group.group_item_is_date, i), date1904);
    }
    out.append("</groupItems>");
  }
  out.append("</fieldGroup>");
}

/// Emits the `formula` attribute of a calculated field or item, a call to a later function under its storage prefix.
void AppendCalculatedFormula(std::string& out, std::string_view formula) {
  // The spelling without a host: a call Mac Excel lacks stays as the model holds it, as the reader leaves it.
  const parser::StorageFunctionNameSpeller spell = storage_call_speller(ExcelHost::kMac365);
  std::string stored;
  for (std::size_t i = 0; i < formula.size();) {
    if (formula[i] == '"' || formula[i] == '\'') {
      i = parser::CopyQuotedRun(formula, i, formula[i], stored);
      continue;
    }
    std::size_t end = i;
    while (end < formula.size() && pivot::is_formula_name_byte(static_cast<unsigned char>(formula[end]))) {
      ++end;
    }
    if (end == i) {
      stored.push_back(formula[i++]);
      continue;
    }
    const std::string_view run = formula.substr(i, end - i);
    stored.append(end < formula.size() && formula[end] == '(' ? spell(run) : std::string(run));
    i = end;
  }
  append_xml_attr_text(out, "formula", stored);
}

/// Emits `<calculatedItems>`; nothing when the cache has none.
void AppendCalculatedItems(std::string& out, const std::vector<pivot::PivotCalculatedItem>& items) {
  if (items.empty()) {
    return;
  }
  append_xml_open_counted(out, "<calculatedItems", items.size());
  for (const pivot::PivotCalculatedItem& item : items) {
    out.append("<calculatedItem");
    if (item.has_field_attr) {
      append_xml_attr_uint(out, "field", item.cache_field_index);
    }
    AppendCalculatedFormula(out, item.formula);
    if (!item.has_area && item.extra_children_xml.empty()) {
      out.append("/>");
      continue;
    }
    out.push_back('>');
    const pivot::PivotArea& area = item.area;
    if (item.has_area) {
      out.append("<pivotArea");
      if (area.cache_index.has_value()) {
        emit_xsd_bool_attr(out, "cacheIndex", *area.cache_index);
      }
      if (area.outline.has_value()) {
        emit_xsd_bool_attr(out, "outline", *area.outline);
      }
      if (area.field_position.has_value()) {
        append_xml_attr_uint(out, "fieldPosition", *area.field_position);
      }
      append_raw_attrs(out, area.extra_attrs);
      if (area.references.empty() && area.extra_children_xml.empty()) {
        out.append("/>");
      } else {
        out.push_back('>');
        if (!area.references.empty()) {
          append_xml_open_counted(out, "<references", area.references.size());
          for (const pivot::PivotAreaReference& ref : area.references) {
            out.append("<reference");
            if (ref.field.has_value()) {
              append_xml_attr_uint(out, "field", *ref.field);
            }
            append_xml_attr_uint(out, "count", ref.items.size());
            append_raw_attrs(out, ref.extra_attrs);
            out.push_back('>');
            for (const std::uint32_t x : ref.items) {
              out.append("<x");
              append_xml_attr_uint(out, "v", x);
              out.append("/>");
            }
            out.append(ref.extra_children_xml);
            out.append("</reference>");
          }
          out.append("</references>");
        }
        out.append(area.extra_children_xml);
        out.append("</pivotArea>");
      }
    }
    out.append(item.extra_children_xml);
    out.append("</calculatedItem>");
  }
  out.append("</calculatedItems>");
}

}  // namespace

PivotCacheWritePlan build_pivot_cache_write_plan(const pivot::PivotCache& cache,
                                                 const std::vector<const pivot::PivotTable*>& tables, bool date1904) {
  PivotCacheWritePlan plan;
  plan.date1904 = date1904;
  // Records filled by hand miss what a refresh reads from the source (number
  // formats among them), so Excel rebuilds such a cache on open.
  plan.refresh_on_load = built_cache_refreshes_on_load(cache);
  plan.fields.resize(cache.fields().size());
  for (std::size_t fi = 0; fi < cache.fields().size(); ++fi) {
    const pivot::PivotCacheField& field = cache.fields()[fi];
    if (field.is_database_field && !field.shared_items.empty()) {
      // An in-place group's pivot items are its group items, which the table lists itself.
      if (pivot::is_in_place_group(field)) {
        continue;
      }
      const bool on_axis = std::any_of(tables.begin(), tables.end(), [fi](const pivot::PivotTable* table) {
        return table != nullptr && fi < table->fields().size() && pivot::is_item_axis(table->fields()[fi].axis);
      });
      if (on_axis) {
        PivotCacheFieldWritePlan& fp = plan.fields[fi];
        fp.completes_items = true;
        fp.items = field.shared_items;
        for (std::size_t k = 0; k < field.shared_items.size(); ++k) {
          fp.item_is_unlisted.push_back(FlagAt(field.shared_item_is_missing, k) ||
                                        FlagAt(field.shared_item_is_calculated, k));
        }
        SortItems(fp);
      }
      continue;
    }
    if (!field.is_database_field || field.shared_items_hints.present) {
      continue;
    }
    if (field.field_group.has_value()) {
      if (IsDateGroupBase(cache, fi)) {
        plan.fields[fi].hints = DateHints(cache, fi, date1904);
        plan.fields[fi].dates = plan.fields[fi].hints.present;
      }
      continue;
    }
    // Only a field some table lays on an axis or lists items for carries shared
    // items; any other field keeps its records inline, whatever their type.
    bool wanted = false;
    for (const pivot::PivotTable* table : tables) {
      if (table != nullptr && fi < table->fields().size()) {
        const pivot::PivotField& pf = table->fields()[fi];
        wanted = wanted || pivot::is_item_axis(pf.axis) || !pf.items.empty();
      }
    }
    PivotCacheFieldWritePlan& fp = plan.fields[fi];
    if (!wanted) {
      std::vector<Value> values;
      std::vector<bool> marks;
      values.reserve(cache.records().size());
      for (const pivot::PivotCacheRecord& record : cache.records()) {
        values.push_back(pivot::cell_value(cache, record, fi));
        marks.push_back(FlagAt(record.cell_is_date, fi));
      }
      fp.hints = pivot::derive_shared_items_hints(values, marks, date1904);
      continue;
    }
    // A date and the number of its serial are two items, as a refresh keeps them.
    std::map<pivot::ItemIdentity, std::uint32_t, pivot::ItemIdentityLess> seen;
    fp.record_index.reserve(cache.records().size());
    for (const pivot::PivotCacheRecord& record : cache.records()) {
      const Value v = pivot::cell_value(cache, record, fi);
      const bool is_date = v.is_number() && FlagAt(record.cell_is_date, fi);
      const auto inserted = seen.emplace(pivot::ItemIdentity{v, is_date}, static_cast<std::uint32_t>(fp.items.size()));
      if (inserted.second) {
        fp.items.push_back(v);
        fp.item_is_date.push_back(is_date);
      }
      fp.record_index.push_back(inserted.first->second);
    }
    fp.derived = true;
    fp.completes_items = true;
    fp.hints = pivot::derive_shared_items_hints(fp.items, fp.item_is_date, date1904);
    SortItems(fp);
  }
  return plan;
}

std::optional<pivot::SharedItemsHints> shared_items_hints_to_write(const pivot::PivotCacheField& field,
                                                                   const PivotCacheFieldWritePlan* plan,
                                                                   bool date1904) {
  if (plan != nullptr && plan->derived) {
    return plan->hints;
  }
  if (field.shared_items_hints.present) {
    return field.shared_items_hints;
  }
  if (field.shared_items.empty()) {
    if (plan != nullptr && plan->hints.present) {
      return plan->hints;
    }
    return std::nullopt;
  }
  // Excel asks to repair shared items that carry no content hints.
  const auto& calculated = field.shared_item_is_calculated;
  if (std::find(calculated.begin(), calculated.end(), true) != calculated.end()) {
    return field.shared_items_hints;
  }
  return pivot::derive_shared_items_hints(field.shared_items, field.shared_item_is_date, date1904);
}

std::string write_pivot_cache_definition(const pivot::PivotCache& cache, const PivotCacheWritePlan* plan) {
  const bool date1904 = plan != nullptr && plan->date1904;
  std::string out;
  // Pre-reserve a rough lower bound: declaration + root attrs + per-field
  // cost. Empirically ~80B per shared item, ~120B per field; this trims
  // a couple of growth-pass reallocations on large caches without
  // bloating the small-cache path.
  std::size_t shared_items_total = 0;
  for (const pivot::PivotCacheField& f : cache.fields()) {
    shared_items_total += f.shared_items.size();
  }
  out.reserve(256 + cache.fields().size() * 96 + shared_items_total * 48);

  out.append(kXmlDecl);
  out.append("<pivotCacheDefinition");
  append_xml_attr(out, "xmlns", kNsSpreadsheetMl);
  append_xml_attr(out, "xmlns:r", kNsOfficeRelationships);
  // A cache with rich records names its records part from the richInfo extension instead; one with invalid
  // records is saved without them unless it keeps an unread records part.
  if (cache.records_invalid() && cache.unread_records_xml().empty()) {
    append_xml_attr(out, "invalid", "1");
  } else if (cache.save_data() && !cache_has_rich_records(cache)) {
    append_xml_attr(out, "r:id", "rId1");
  }
  append_xml_attr_uint(out, "recordCount", cache.record_count_to_save());
  // A cache built in memory whose records no refresh filled asks Excel to
  // rebuild the report on open, as does a plan whose caller found a table it
  // could not write lines for. Otherwise the captured attributes stand.
  const bool refresh_on_load =
      (plan != nullptr ? plan->refresh_on_load : built_cache_refreshes_on_load(cache)) || cache.refresh_on_load();
  if (refresh_on_load) {
    append_xml_attr(out, "refreshOnLoad", "1");
  } else if (cache.refresh_on_load_attr().has_value()) {
    append_xml_attr(out, "refreshOnLoad", "0");
  }
  if (!cache.save_data()) {
    emit_xsd_bool_attr(out, "saveData", false);
  }
  if (cache.missing_items_limit().has_value()) {
    append_xml_attr_uint(out, "missingItemsLimit", *cache.missing_items_limit());
  }
  // A cache no refresh dated is saved with refreshedDate 0, as Excel saves one.
  if (!detail::HasRawAttr(cache.passthrough_attrs(), "refreshedDate")) {
    append_xml_attr(out, "refreshedDate", "0");
  }
  // A cache built in memory carries the version triple every Excel-saved cache has.
  if (cache_built_in_memory(cache)) {
    append_xml_attr_uint(out, "createdVersion", kBuiltCacheCreatedVersion);
    append_xml_attr_uint(out, "refreshedVersion", kBuiltCacheRefreshedVersion);
    append_xml_attr_uint(out, "minRefreshableVersion", kBuiltCacheMinRefreshableVersion);
  }
  // Re-emit any unmodelled root attributes captured on read (refreshedBy,
  // refreshedDate, createdVersion, ...).
  for (const auto& attr : cache.passthrough_attrs()) {
    if (!refresh_on_load || attr.first != "refreshOnLoad") {
      append_xml_attr(out, attr.first, attr.second);
    }
  }
  out.append(">");

  // Re-emit the `<cacheSource>` with its `<worksheetSource>` child when
  // the reader captured one, so Excel's Refresh can locate the source
  // range / defined name. Falls back to the minimal self-closing form
  // for caches built from scratch (no source captured).
  const pivot::WorksheetSource& wsrc = cache.worksheet_source();
  out.append("<cacheSource");
  if (cache.cache_source_attrs().empty()) {
    append_xml_attr(out, "type", "worksheet");
  } else {
    append_raw_attrs(out, cache.cache_source_attrs());
  }
  if (wsrc.present) {
    out.append("><worksheetSource");
    if (!wsrc.ref.empty()) {
      append_xml_attr(out, "ref", wsrc.ref);
    }
    if (!wsrc.sheet.empty()) {
      append_xml_attr(out, "sheet", wsrc.sheet);
    }
    if (!wsrc.name.empty()) {
      append_xml_attr(out, "name", wsrc.name);
    }
    out.append("/>");
    out.append(cache.cache_source_children_xml());
    out.append("</cacheSource>");
  } else if (!cache.cache_source_children_xml().empty()) {
    out.append(">");
    out.append(cache.cache_source_children_xml());
    out.append("</cacheSource>");
  } else {
    out.append("/>");
  }

  append_xml_open_counted(out, "<cacheFields", cache.fields().size());

  std::size_t field_index = 0;
  for (const pivot::PivotCacheField& field : cache.fields()) {
    const PivotCacheFieldWritePlan* field_plan = field_write_plan(plan, field_index);
    const PivotCacheFieldWritePlan* derived = field_plan != nullptr && field_plan->derived ? field_plan : nullptr;
    ++field_index;
    out.append("<cacheField");
    append_xml_attr(out, "name", field.name);
    if (field.caption.has_value()) {
      append_xml_attr(out, "caption", *field.caption);
    }
    if (field.num_fmt_id.has_value()) {
      append_xml_attr_uint(out, "numFmtId", *field.num_fmt_id);
    }
    if (field.formula.has_value()) {
      AppendCalculatedFormula(out, *field.formula);
    }
    // `databaseField` defaults to true; emit `="0"` only for a
    // grouping-derived field so it is excluded from record output on read.
    if (!field.is_database_field) {
      emit_xsd_bool_attr(out, "databaseField", false);
    }
    append_raw_attrs(out, field.extra_attrs);
    if (field.formula.has_value()) {
      // A calculated field carries no shared items or group.
      if (field.trailing_children_xml.empty()) {
        out.append("/>");
      } else {
        out.append(">");
        out.append(field.trailing_children_xml);
        out.append("</cacheField>");
      }
      continue;
    }
    out.append(">");

    const bool group_field = !field.is_database_field && field.field_group.has_value() && field.shared_items.empty() &&
                             !field.shared_items_hints.present;
    if (group_field) {
      // A group field takes its items from `<groupItems>`; Excel writes no
      // `<sharedItems>` for it.
    } else if (derived != nullptr) {
      out.append("<sharedItems");
      const pivot::SharedItemsHints hints = *shared_items_hints_to_write(field, derived, date1904);
      AppendSharedItemsHints(out, hints);
      CloseSharedItemsHints(out, hints, derived->items.size());
      for (std::size_t i = 0; i < derived->items.size(); ++i) {
        AppendInlineTypedValue(out, derived->items[i], FlagAt(derived->item_is_date, i), date1904);
      }
      out.append("</sharedItems>");
    } else if (field.shared_items.empty()) {
      // Range-typed field: re-emit the captured numeric / date range +
      // grouping hints so Excel's Refresh keeps its grouping boundaries.
      // Falls back to a minimal `containsNumber="1"` placeholder when the
      // field was built from scratch with no records to derive hints from.
      out.append("<sharedItems");
      const std::optional<pivot::SharedItemsHints> hints = shared_items_hints_to_write(field, field_plan, date1904);
      if (hints.has_value()) {
        AppendSharedItemsHints(out, *hints);
        CloseSharedItemsHints(out, *hints, std::nullopt);
      } else {
        emit_xsd_bool_attr(out, "containsNumber", true);
        out.append("/>");
      }
    } else {
      // Discrete field: emit any captured content hints (containsBlank /
      // containsString / ...) alongside the item count so a discrete
      // field's hints survive the round trip instead of being dropped.
      out.append("<sharedItems");
      const pivot::SharedItemsHints hints = *shared_items_hints_to_write(field, field_plan, date1904);
      AppendSharedItemsHints(out, hints);
      CloseSharedItemsHints(out, hints, field.shared_items.size());
      for (std::size_t i = 0; i < field.shared_items.size(); ++i) {
        AppendSharedItem(out, field.shared_items[i], FlagAt(field.shared_item_is_date, i),
                         FlagAt(field.shared_item_is_missing, i), FlagAt(field.shared_item_is_calculated, i), date1904);
      }
      out.append("</sharedItems>");
    }
    if (field.field_group.has_value()) {
      const std::optional<std::uint32_t> base = field.field_group->base;
      const pivot::SharedItemsHints* base_hints = nullptr;
      if (base.has_value() && *base < cache.fields().size()) {
        base_hints = &cache.fields()[*base].shared_items_hints;
        if (!base_hints->present && plan != nullptr && *base < plan->fields.size()) {
          base_hints = &plan->fields[*base].hints;
        }
      }
      AppendFieldGroup(out, *field.field_group, base_hints, date1904);
    }
    out.append(field.trailing_children_xml);
    out.append("</cacheField>");
  }

  out.append("</cacheFields>");
  out.append(cache.trailing_children_xml());
  AppendCalculatedItems(out, cache.calculated_items());
  const std::string extensions = with_saved_cache_extensions(cache);
  out.append(cache.source_clean() ? with_data_source_clean(extensions) : extensions);
  out.append("</pivotCacheDefinition>");
  return out;
}

std::string write_pivot_cache_records(const pivot::PivotCache& cache, const PivotCacheWritePlan* plan) {
  if (!cache.unread_records_xml().empty()) {
    return cache.unread_records_xml();
  }
  const bool date1904 = plan != nullptr && plan->date1904;
  std::string out;
  // Per-record cost is roughly 7B (`<r></r>`) + per-cell cost. `<x v="N"/>`
  // is ~10B for small N, inline-typed cells run ~12B for blanks up to
  // ~60B for short text payloads. Reserve a conservative lower bound to
  // skip the first few reallocations.
  const std::size_t field_count = cache.fields().size();
  out.reserve(128 + cache.records().size() * (16 + field_count * 12));

  out.append(kXmlDecl);
  out.append("<pivotCacheRecords");
  append_xml_attr(out, "xmlns", kNsSpreadsheetMl);
  append_xml_open_counted(out, "", cache.records().size());

  std::size_t record_ordinal = 0;
  for (const pivot::PivotCacheRecord& record : cache.records()) {
    const std::size_t r = record_ordinal++;
    out.append("<r>");
    for (std::size_t i = 0; i < field_count; ++i) {
      // Only database fields carry a per-record cell; grouping-derived
      // fields (`databaseField="0"`) are excluded so the record arity
      // matches Excel's (one cell per database field).
      if (!cache.fields()[i].is_database_field) {
        continue;
      }
      if (plan != nullptr && i < plan->fields.size() && plan->fields[i].derived &&
          r < plan->fields[i].record_index.size()) {
        out.append("<x");
        append_xml_attr_uint(out, "v", plan->fields[i].record_index[r]);
        out.append("/>");
        continue;
      }
      const bool as_date =
          FlagAt(record.cell_is_date, i) || (plan != nullptr && i < plan->fields.size() && plan->fields[i].dates);
      AppendRecordCell(out, record, i, ClassifyRecordCell(cache, record, i, as_date, date1904), date1904);
    }
    out.append("</r>");
  }

  out.append("</pivotCacheRecords>");
  return out;
}

std::uint64_t pivot_cache_records_fingerprint(const pivot::PivotCache& cache) {
  Fnv1a64Stream h;
  if (!cache.unread_records_xml().empty()) {
    h.byte('U');
    h.text(cache.unread_records_xml());
    return h.value();
  }
  // As `write_pivot_cache_records(cache)` with no plan: date1904 is false and a cell is a date by its own flag only.
  constexpr bool kDate1904 = false;
  h.byte('W');
  h.u64(cache.records().size());
  const std::size_t field_count = cache.fields().size();
  for (const pivot::PivotCacheRecord& record : cache.records()) {
    h.byte('r');
    for (std::size_t i = 0; i < field_count; ++i) {
      if (!cache.fields()[i].is_database_field) {
        continue;
      }
      const PivotRecordCellKind kind = ClassifyRecordCell(cache, record, i, FlagAt(record.cell_is_date, i), kDate1904);
      h.byte(static_cast<std::uint8_t>(kind));
      switch (kind) {
        case PivotRecordCellKind::kIndexText:
          h.text(*pivot::live_index_text(record, i)->text);
          break;
        case PivotRecordCellKind::kIndexInt:
          h.u64(static_cast<std::uint64_t>(ClampedIndex(record.cells[i].as_number())));
          break;
        case PivotRecordCellKind::kDate:
          h.text(pivot::group_date_iso(record.cells[i].as_number(), kDate1904));
          break;
        case PivotRecordCellKind::kText:
          h.text(record.cells[i].as_text());
          break;
        case PivotRecordCellKind::kNumber: {
          // `append_xml_number` spells zero and subnormals alike as "0"; every other finite double has its own text.
          const double v = record.cells[i].as_number();
          if (!(std::fabs(v) >= std::numeric_limits<double>::min())) {
            h.byte(0);
          } else {
            std::uint64_t bits = 0;
            std::memcpy(&bits, &v, sizeof bits);
            h.byte(1);
            h.u64(bits);
          }
          break;
        }
        case PivotRecordCellKind::kBool:
          h.byte(record.cells[i].as_boolean() ? 1 : 0);
          break;
        case PivotRecordCellKind::kError:
          h.text(display_name(record.cells[i].as_error()));
          break;
        default:
          break;
      }
    }
  }
  return h.value();
}

}  // namespace formulon::io
