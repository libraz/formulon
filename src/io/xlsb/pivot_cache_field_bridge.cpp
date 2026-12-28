// The per-field codec of the XLSB pivot cache bridge: shared items, their hints and the field group.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "io/xlsb/pivot_cache_bridge_internal.h"
#include "io/xlsb/pivot_cache_group_records.h"
#include "io/xsd_double.h"
#include "pivot/date_serial.h"
#include "pivot/field_grouping.h"
#include "utils/date_time.h"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using namespace pivot_cache_bridge_detail;

/// BrtBeginPCDFAtbl bits the definition codec names only in combination:
/// `containsSemiMixedTypes` and `containsString`.
constexpr std::uint16_t kAtblSemiMixed = 0x0001U;
constexpr std::uint16_t kAtblString = 0x0008U;

/// NotWritable() naming the cache shape the writer refuses.
Error NotWritableBecause(const std::string& what) {
  Error error = NotWritable();
  error.message = "xlsb pivot cache: this writer cannot write " + what;
  return error;
}

std::string NumberText(double value) {
  std::string out;
  append_xml_number(out, value);
  return out;
}

// ---------------------------------------------------------------------------
// Dates of the shared-item runs: Excel's calendar, where serial 0 of the 1900
// system is 1900-01-00 and serial 60 the phantom 1900-02-29.

Expected<double, Error> RunDateSerial(const pcd::Date& date, bool date1904) {
  if (date.hour != 0U || date.minute != 0U || date.second != 0U) {
    // A timed item is spelled like a timed record cell, a time with no day on 1900-01-00 included.
    const cache_records::RecordDate timed{date.year, date.month, date.day, date.hour, date.minute, date.second};
    return record_date_serial(timed, date1904);
  }
  if (date.month < 1U || date.month > 12U) {
    return Corrupt("shared date item is not a calendar date");
  }
  const double serial = date_time::serial_from_ymd(date.year, date.month, date.day, date1904);
  const date_time::YMD back = date_time::legacy_ymd(serial, date1904);
  if (!pivot::is_valid_date_serial(serial, date1904) || back.y != date.year || back.m != date.month ||
      back.d != date.day) {
    return Corrupt("shared date item is not a calendar date");
  }
  return serial;
}

std::optional<pcd::Date> RunDate(double serial, bool date1904) {
  if (!pivot::is_valid_date_serial(serial, date1904)) {
    return std::nullopt;
  }
  if (serial != std::floor(serial)) {
    auto timed = record_date_from_serial(serial, date1904);
    if (!timed) {
      return std::nullopt;
    }
    const cache_records::RecordDate& t = timed.value();
    return pcd::Date{t.year, t.month, t.day, t.hour, t.minute, t.second};
  }
  const date_time::YMD ymd = date_time::legacy_ymd(serial, date1904);
  pcd::Date date;
  date.year = static_cast<std::uint16_t>(ymd.y);
  date.month = static_cast<std::uint16_t>(ymd.m);
  date.day = static_cast<std::uint8_t>(ymd.d);
  return date;
}

/// The ISO text the xlsx reader stores for a date serial; one that does not read back to the same serial (a
/// fraction of a second) has no text form.
Expected<std::string, Error> DateIso(double serial, bool date1904) {
  if (!pivot::is_valid_date_serial(serial, date1904)) {
    return Corrupt("cache date bound outside the date range");
  }
  std::string iso = pivot::group_date_iso(serial, date1904);
  if (pivot::group_date_serial(iso, date1904) != std::optional<double>(serial)) {
    return Unmeasured("cache date bound that is not a whole second");
  }
  return iso;
}

/// The serial of ISO text written back, when it names one exactly.
std::optional<double> IsoSerial(const std::string& iso, bool date1904) {
  const std::optional<double> serial = pivot::group_date_serial(iso, date1904);
  if (!serial || pivot::group_date_iso(*serial, date1904) != iso) {
    return std::nullopt;
  }
  return serial;
}

// ---------------------------------------------------------------------------
// Read.

void ReadHintFlag(std::uint16_t flags, std::uint16_t bit, bool schema_default, bool* value, bool* has) {
  const bool set = (flags & bit) != 0U;
  if (set != schema_default) {
    *value = set;
    *has = true;
  }
}

/// `<sharedItems>` attributes as the xlsx reader keeps them: only the ones that differ from the schema default
/// are present, which is how Excel writes them.
Expected<pivot::SharedItemsHints, Error> ReadHints(const pcd::ItemTable& table, bool date1904) {
  pivot::SharedItemsHints h;
  const std::uint16_t f = table.flags;
  ReadHintFlag(f, kAtblSemiMixed, true, &h.contains_semi_mixed, &h.has_contains_semi_mixed);
  ReadHintFlag(f, pcd::kAtblNonDate, true, &h.contains_non_date, &h.has_contains_non_date);
  ReadHintFlag(f, pcd::kAtblDate, false, &h.contains_date, &h.has_contains_date);
  ReadHintFlag(f, kAtblString, true, &h.contains_string, &h.has_contains_string);
  ReadHintFlag(f, pcd::kAtblBlank, false, &h.contains_blank, &h.has_contains_blank);
  ReadHintFlag(f, pcd::kAtblMixedTypes, false, &h.contains_mixed_types, &h.has_contains_mixed_types);
  ReadHintFlag(f, pcd::kAtblNumber, false, &h.contains_number, &h.has_contains_number);
  ReadHintFlag(f, pcd::kAtblInteger, false, &h.contains_integer, &h.has_contains_integer);
  ReadHintFlag(f, pcd::kAtblLongText, false, &h.long_text, &h.has_long_text);
  if ((f & pcd::kAtblMinMax) != 0U) {
    const std::uint16_t shape = f & (pcd::kAtblDate | pcd::kAtblNumber);
    if (shape == pcd::kAtblDate) {
      ASSIGN_OR_RETURN(h.min_date, DateIso(table.min, date1904));
      ASSIGN_OR_RETURN(h.max_date, DateIso(table.max, date1904));
      h.has_min_date = true;
      h.has_max_date = true;
    } else if (shape == pcd::kAtblNumber) {
      h.min_value = NumberText(table.min);
      h.max_value = NumberText(table.max);
      h.has_min_value = true;
      h.has_max_value = true;
    } else {
      return Unmeasured("shared items range over both dates and numbers");
    }
  }
  h.present = h.has_contains_number || h.has_contains_integer || h.has_contains_date || h.has_contains_string ||
              h.has_contains_blank || h.has_contains_semi_mixed || h.has_contains_non_date ||
              h.has_contains_mixed_types || h.has_long_text || h.has_min_value || h.has_min_date;
  return h;
}

void PushItem(pivot::PivotCacheField& field, Value value, bool is_date, std::uint8_t attributes) {
  field.shared_items.push_back(value);
  field.shared_item_is_date.push_back(is_date);
  field.shared_item_is_calculated.push_back((attributes & pcd::kItemFormula) != 0U);
  field.shared_item_is_missing.push_back((attributes & pcd::kItemUnused) != 0U);
}

Expected<void, Error> ReadItems(const pcd::ItemTable& table, pivot::PivotCache& cache, pivot::PivotCacheField& field,
                                bool date1904) {
  // A row of plain items of one type the writer would group differently (single records reaching the run length,
  // or a run beside more of its type) has no Excel-saved sample.
  enum class Plain : std::uint8_t { kNone, kString, kNumber, kDate };
  Plain last = Plain::kNone;
  std::size_t last_count = 0;
  for (const pcd::ItemEntry& entry : table.entries) {
    Plain kind = Plain::kNone;
    if (entry.is_run) {
      kind = entry.run.type == pcd::RunType::kStrings   ? Plain::kString
             : entry.run.type == pcd::RunType::kNumbers ? Plain::kNumber
                                                        : Plain::kDate;
    } else if (entry.item.type == pcd::ItemType::kString) {
      kind = Plain::kString;
    } else if (entry.item.type == pcd::ItemType::kNumber) {
      kind = Plain::kNumber;
    } else if (entry.item.type == pcd::ItemType::kDate) {
      kind = Plain::kDate;
    }
    const std::size_t count = entry.is_run ? entry.run.size() : 1U;
    last_count = kind != Plain::kNone && kind == last ? last_count + count : count;
    last = kind;
    if (kind != Plain::kNone && last_count >= pivot_records::kMinItemRunLength &&
        (!entry.is_run || last_count != count)) {
      return Unmeasured("shared items grouped other than Excel groups them");
    }
    if (!entry.is_run) {
      const pcd::Item& item = entry.item;
      switch (item.type) {
        case pcd::ItemType::kString:
          PushItem(field, Value::text(StoreText(cache, item.text)), false, 0U);
          break;
        case pcd::ItemType::kNumber:
          PushItem(field, Value::number(item.number), false, 0U);
          break;
        case pcd::ItemType::kAttributedString:
          if (item.attributes == 0U) {
            return Unmeasured("attributed string item without an attribute");
          }
          PushItem(field, Value::text(StoreText(cache, item.text)), false, item.attributes);
          break;
        case pcd::ItemType::kAttributedMissing:
          if (item.attributes == 0U) {
            return Unmeasured("attributed missing item without an attribute");
          }
          PushItem(field, Value::blank(), false, item.attributes);
          break;
        case pcd::ItemType::kAttributedNumber:
          if (item.attributes == 0U) {
            return Unmeasured("attributed number item without an attribute");
          }
          PushItem(field, Value::number(item.number), false, item.attributes);
          break;
        case pcd::ItemType::kMissing:
          PushItem(field, Value::blank(), false, 0U);
          break;
        case pcd::ItemType::kBoolean:
          PushItem(field, Value::boolean(item.boolean), false, 0U);
          break;
        case pcd::ItemType::kError: {
          ASSIGN_OR_RETURN(const ErrorCode code, ErrorOfCode(item.error, "shared error item code"));
          PushItem(field, Value::error(code), false, 0U);
          break;
        }
        case pcd::ItemType::kDate: {
          ASSIGN_OR_RETURN(const double serial, RunDateSerial(item.date, date1904));
          PushItem(field, Value::number(serial), true, 0U);
          break;
        }
      }
      continue;
    }
    const pcd::ItemRun& run = entry.run;
    if (run.size() < pivot_records::kMinItemRunLength) {
      return Unmeasured("shared item run shorter than any Excel writes");
    }
    switch (run.type) {
      case pcd::RunType::kNumbers:
        for (const double number : run.numbers) {
          PushItem(field, Value::number(number), false, 0U);
        }
        break;
      case pcd::RunType::kStrings:
        for (const std::string& text : run.strings) {
          PushItem(field, Value::text(StoreText(cache, text)), false, 0U);
        }
        break;
      case pcd::RunType::kDates:
        for (const pcd::Date& date : run.dates) {
          ASSIGN_OR_RETURN(const double serial, RunDateSerial(date, date1904));
          PushItem(field, Value::number(serial), true, 0U);
        }
        break;
    }
  }
  return Expected<void, Error>::Ok();
}

/// The model period of a BrtBeginPCDFGRange `groupBy`, or nullopt past ST_GroupBy.
std::optional<pivot::GroupBy> MeasuredGroupBy(std::uint8_t code) {
  if (code > pivot_group::kGroupByYears) {
    return std::nullopt;
  }
  return static_cast<pivot::GroupBy>(code);
}
static_assert(static_cast<std::uint8_t>(pivot::GroupBy::Range) == pivot_group::kGroupByRange &&
              static_cast<std::uint8_t>(pivot::GroupBy::Seconds) == pivot_group::kGroupBySeconds &&
              static_cast<std::uint8_t>(pivot::GroupBy::Minutes) == pivot_group::kGroupByMinutes &&
              static_cast<std::uint8_t>(pivot::GroupBy::Hours) == pivot_group::kGroupByHours &&
              static_cast<std::uint8_t>(pivot::GroupBy::Days) == pivot_group::kGroupByDays &&
              static_cast<std::uint8_t>(pivot::GroupBy::Months) == pivot_group::kGroupByMonths &&
              static_cast<std::uint8_t>(pivot::GroupBy::Quarters) == pivot_group::kGroupByQuarters &&
              static_cast<std::uint8_t>(pivot::GroupBy::Years) == pivot_group::kGroupByYears);

Expected<pivot::FieldGroup, Error> ReadGroup(const std::vector<pivot_records::RawRecord>& records,
                                             pivot::PivotCache& cache, bool date1904) {
  std::size_t pos = 0;
  ASSIGN_OR_RETURN(const pivot_group::FieldGroup group, pivot_group::decode_field_group(records, &pos));
  if (pos != records.size()) {
    return Corrupt("field group is followed by records outside its block");
  }
  pivot::FieldGroup out;
  if (group.par != pivot_group::kNoField) {
    out.par = group.par;
  }
  if (group.base != pivot_group::kNoField) {
    out.base = group.base;
  }
  if (group.range) {
    const pivot_group::RangeGroup& r = *group.range;
    constexpr std::uint8_t kKnown =
        pivot_group::kRangeAutoStart | pivot_group::kRangeAutoEnd | pivot_group::kRangeDates;
    const std::optional<pivot::GroupBy> by = MeasuredGroupBy(r.group_by);
    // A numeric range groups by `range` over numbers; every period groups dates.
    const bool dates = (r.flags & pivot_group::kRangeDates) != 0U;
    if (!by || (r.flags & ~kKnown) != 0U || dates != (*by != pivot::GroupBy::Range)) {
      return Unmeasured("range group whose period and value type disagree");
    }
    out.kind = pivot::GroupKind::Range;
    out.range.by = *by;
    out.range.is_date = dates;
    if (dates) {
      ASSIGN_OR_RETURN(out.range.start_date, DateIso(r.start, date1904));
      ASSIGN_OR_RETURN(out.range.end_date, DateIso(r.end, date1904));
    } else {
      out.range.start_num = r.start;
      out.range.end_num = r.end;
    }
    out.range.auto_start = (r.flags & pivot_group::kRangeAutoStart) != 0U;
    out.range.auto_end = (r.flags & pivot_group::kRangeAutoEnd) != 0U;
    out.range.interval = *by == pivot::GroupBy::Days ? pivot::load_day_interval(r.interval) : r.interval;
  }
  if (group.items) {
    for (const std::string& text : *group.items) {
      out.group_items.push_back(Value::text(StoreText(cache, text)));
      out.group_item_is_date.push_back(false);
    }
  }
  if (group.discrete) {
    if (out.group_items.empty()) {
      return Unmeasured("discrete group without group items");
    }
    for (const std::uint32_t index : *group.discrete) {
      if (index >= out.group_items.size()) {
        return Corrupt("discrete group maps a base item to a group item it does not list");
      }
    }
    out.kind = pivot::GroupKind::Discrete;
    out.discrete_map = *group.discrete;
  }
  return out;
}

// ---------------------------------------------------------------------------
// Write. Every helper returns false for a model state the records cannot hold.

std::uint16_t HintBit(bool has, bool value, bool schema_default, std::uint16_t bit) {
  return (has ? value : schema_default) ? bit : 0U;
}

bool WriteHints(const pivot::SharedItemsHints& h, bool date1904, pcd::ItemTable* table) {
  if (!h.extra_attrs.empty()) {
    return false;
  }
  std::uint16_t f = pcd::kAtblAlways;
  f |= HintBit(h.has_contains_semi_mixed, h.contains_semi_mixed, true, kAtblSemiMixed);
  f |= HintBit(h.has_contains_non_date, h.contains_non_date, true, pcd::kAtblNonDate);
  f |= HintBit(h.has_contains_date, h.contains_date, false, pcd::kAtblDate);
  f |= HintBit(h.has_contains_string, h.contains_string, true, kAtblString);
  f |= HintBit(h.has_contains_blank, h.contains_blank, false, pcd::kAtblBlank);
  f |= HintBit(h.has_contains_mixed_types, h.contains_mixed_types, false, pcd::kAtblMixedTypes);
  f |= HintBit(h.has_contains_number, h.contains_number, false, pcd::kAtblNumber);
  f |= HintBit(h.has_contains_integer, h.contains_integer, false, pcd::kAtblInteger);
  f |= HintBit(h.has_long_text, h.long_text, false, pcd::kAtblLongText);
  const bool values = h.has_min_value || h.has_max_value;
  const bool dates = h.has_min_date || h.has_max_date;
  const std::uint16_t shape = f & (pcd::kAtblDate | pcd::kAtblNumber);
  if (values) {
    if (dates || !h.has_min_value || !h.has_max_value || shape != pcd::kAtblNumber ||
        !parse_xsd_double(h.min_value, &table->min) || !parse_xsd_double(h.max_value, &table->max)) {
      return false;
    }
    f |= pcd::kAtblMinMax;
  } else if (dates) {
    if (!h.has_min_date || !h.has_max_date || shape != pcd::kAtblDate) {
      return false;
    }
    const std::optional<double> min = IsoSerial(h.min_date, date1904);
    const std::optional<double> max = IsoSerial(h.max_date, date1904);
    if (!min || !max) {
      return false;
    }
    table->min = *min;
    table->max = *max;
    f |= pcd::kAtblMinMax;
  }
  table->flags = f;
  return true;
}

/// One shared item's record shape.
enum class ItemClass : std::uint8_t {
  kString,
  kNumber,
  kDate,
  kAttributedString,
  kAttributedMissing,
  kAttributedNumber,
  kMissing,
  kBoolean,
  kError
};

bool ClassifyItem(const pivot::PivotCacheField& field, std::size_t i, ItemClass* out, std::uint8_t* attributes) {
  const Value& v = field.shared_items[i];
  const bool is_date = FlagAt(field.shared_item_is_date, i);
  *attributes = static_cast<std::uint8_t>((FlagAt(field.shared_item_is_missing, i) ? pcd::kItemUnused : 0U) |
                                          (FlagAt(field.shared_item_is_calculated, i) ? pcd::kItemFormula : 0U));
  if (v.is_text() && !is_date) {
    *out = *attributes != 0U ? ItemClass::kAttributedString : ItemClass::kString;
    return true;
  }
  if (v.is_blank() && !is_date) {
    *out = *attributes != 0U ? ItemClass::kAttributedMissing : ItemClass::kMissing;
    return true;
  }
  if (v.is_number() && !is_date && *attributes != 0U) {
    *out = ItemClass::kAttributedNumber;
    return true;
  }
  // Only a string, a blank or a number carries the attribute block.
  if (*attributes != 0U) {
    return false;
  }
  if (v.is_number()) {
    *out = is_date ? ItemClass::kDate : ItemClass::kNumber;
    return true;
  }
  if (is_date) {
    return false;
  }
  if (v.is_boolean()) {
    *out = ItemClass::kBoolean;
    return true;
  }
  if (v.is_error()) {
    std::uint8_t code = 0;
    *out = ItemClass::kError;
    return CodeOfError(v.as_error(), &code);
  }
  return false;
}

bool WriteItems(const pivot::PivotCacheField& field, bool date1904, pcd::ItemTable* table) {
  const std::size_t n = field.shared_items.size();
  std::size_t i = 0;
  while (i < n) {
    ItemClass cls = ItemClass::kString;
    std::uint8_t attributes = 0;
    if (!ClassifyItem(field, i, &cls, &attributes)) {
      return false;
    }
    if (cls != ItemClass::kString && cls != ItemClass::kNumber && cls != ItemClass::kDate) {
      const Value& v = field.shared_items[i];
      pcd::ItemEntry entry;
      entry.item.attributes = attributes;
      switch (cls) {
        case ItemClass::kAttributedString:
          entry.item.type = pcd::ItemType::kAttributedString;
          entry.item.text = std::string(v.as_text());
          break;
        case ItemClass::kAttributedMissing:
          entry.item.type = pcd::ItemType::kAttributedMissing;
          break;
        case ItemClass::kAttributedNumber:
          entry.item.type = pcd::ItemType::kAttributedNumber;
          entry.item.number = v.as_number();
          break;
        case ItemClass::kMissing:
          entry.item.type = pcd::ItemType::kMissing;
          break;
        case ItemClass::kBoolean:
          entry.item.type = pcd::ItemType::kBoolean;
          entry.item.boolean = v.as_boolean();
          break;
        default:
          entry.item.type = pcd::ItemType::kError;
          entry.item.error = static_cast<std::uint8_t>(ooxml_code(v.as_error()));
          break;
      }
      table->entries.push_back(std::move(entry));
      ++i;
      continue;
    }
    std::size_t end = i + 1U;
    while (end < n) {
      ItemClass next = ItemClass::kString;
      std::uint8_t next_attributes = 0;
      if (!ClassifyItem(field, end, &next, &next_attributes) || next != cls) {
        break;
      }
      ++end;
    }
    if (end - i >= pivot_records::kMinItemRunLength) {
      pcd::ItemEntry entry;
      entry.is_run = true;
      for (std::size_t k = i; k < end; ++k) {
        const Value& v = field.shared_items[k];
        if (cls == ItemClass::kString) {
          entry.run.type = pcd::RunType::kStrings;
          entry.run.strings.emplace_back(v.as_text());
        } else if (cls == ItemClass::kNumber) {
          entry.run.type = pcd::RunType::kNumbers;
          entry.run.numbers.push_back(v.as_number());
        } else {
          const std::optional<pcd::Date> date = RunDate(v.as_number(), date1904);
          if (!date) {
            return false;
          }
          entry.run.type = pcd::RunType::kDates;
          entry.run.dates.push_back(*date);
        }
      }
      table->entries.push_back(std::move(entry));
    } else {
      for (std::size_t k = i; k < end; ++k) {
        pcd::ItemEntry entry;
        if (cls == ItemClass::kString) {
          entry.item.type = pcd::ItemType::kString;
          entry.item.text = std::string(field.shared_items[k].as_text());
        } else if (cls == ItemClass::kNumber) {
          entry.item.type = pcd::ItemType::kNumber;
          entry.item.number = field.shared_items[k].as_number();
        } else {
          const std::optional<pcd::Date> date = RunDate(field.shared_items[k].as_number(), date1904);
          if (!date) {
            return false;
          }
          entry.item.type = pcd::ItemType::kDate;
          entry.item.date = *date;
        }
        table->entries.push_back(std::move(entry));
      }
    }
    i = end;
  }
  return true;
}

/// The measured discrete group: a group field directly over a database field that is not itself grouped, listing
/// fewer than pivot_records::kMinItemRunLength group items, with each base item mapped to one of them.
Expected<void, Error> WriteDiscrete(const pivot::FieldGroup& in, const pivot::PivotCache& cache,
                                    pivot_group::FieldGroup* group) {
  if (in.par) {
    return NotWritableBecause("a discrete group that a further group field groups");
  }
  if (!in.base || *in.base >= cache.fields().size()) {
    return NotWritableBecause("a discrete group with no base field");
  }
  const pivot::PivotCacheField& base = cache.fields()[*in.base];
  if (!base.is_database_field || (base.field_group && base.field_group->kind != pivot::GroupKind::None)) {
    return NotWritableBecause("a discrete group over a field that is itself a group");
  }
  if (in.group_items.size() >= pivot_records::kMinItemRunLength) {
    return NotWritableBecause("a discrete group listing four or more group items");
  }
  if (in.discrete_map.size() != base.shared_items.size()) {
    return NotWritableBecause("a discrete group whose map does not cover its base field's items");
  }
  for (const std::uint32_t index : in.discrete_map) {
    if (index >= in.group_items.size()) {
      return NotWritableBecause("a discrete group mapping a base item to a group item it does not list");
    }
  }
  group->discrete = in.discrete_map;
  return Expected<void, Error>::Ok();
}

Expected<void, Error> WriteGroup(const pivot::FieldGroup& in, const pivot::PivotCache& cache, bool date1904,
                                 std::vector<pivot_records::RawRecord>* out) {
  if (!in.extra_attrs.empty()) {
    return NotWritableBecause("a field group attribute it does not model");
  }
  pivot_group::FieldGroup group;
  group.par = in.par.value_or(pivot_group::kNoField);
  group.base = in.base.value_or(pivot_group::kNoField);
  if (in.kind == pivot::GroupKind::Discrete) {
    RETURN_IF_ERROR(WriteDiscrete(in, cache, &group));
  }
  if (in.kind == pivot::GroupKind::Range) {
    const pivot::RangeGroup& r = in.range;
    if (!MeasuredGroupBy(static_cast<std::uint8_t>(r.by)) || r.is_date != (r.by != pivot::GroupBy::Range)) {
      return NotWritableBecause("a range group whose period and value type disagree");
    }
    const std::optional<double> start = r.is_date ? IsoSerial(r.start_date, date1904) : r.start_num;
    const std::optional<double> end = r.is_date ? IsoSerial(r.end_date, date1904) : r.end_num;
    if (!start || !end) {
      return NotWritableBecause("a range group bound that is not a date");
    }
    pivot_group::RangeGroup range;
    range.group_by = static_cast<std::uint8_t>(r.by);
    range.flags = static_cast<std::uint8_t>((r.is_date ? pivot_group::kRangeDates : 0U) |
                                            (r.auto_start ? pivot_group::kRangeAutoStart : 0U) |
                                            (r.auto_end ? pivot_group::kRangeAutoEnd : 0U));
    range.start = *start;
    range.end = *end;
    range.interval = r.interval;
    group.range = range;
  }
  if (!in.group_items.empty()) {
    std::vector<std::string> items;
    for (std::size_t i = 0; i < in.group_items.size(); ++i) {
      if (!in.group_items[i].is_text() || FlagAt(in.group_item_is_date, i)) {
        return NotWritableBecause("a group item that is not text");
      }
      items.emplace_back(in.group_items[i].as_text());
    }
    group.items = std::move(items);
  }
  pivot_group::encode_field_group(group, out);
  return Expected<void, Error>::Ok();
}

}  // namespace

namespace pivot_cache_bridge_detail {

Expected<pivot::PivotCacheField, Error> ReadField(const pcd::Field& in, pivot::PivotCache& cache, bool date1904) {
  pivot::PivotCacheField field;
  field.name = in.name;
  field.is_database_field = (in.flags & pcd::kFieldDatabase) != 0U;
  field.caption = in.caption;
  field.num_fmt_id = in.num_fmt_id;
  if (in.items) {
    ASSIGN_OR_RETURN(field.shared_items_hints, ReadHints(*in.items, date1904));
    RETURN_IF_ERROR(ReadItems(*in.items, cache, field, date1904));
  }
  if (!in.grouping.empty()) {
    ASSIGN_OR_RETURN(field.field_group, ReadGroup(in.grouping, cache, date1904));
  }
  return field;
}

Expected<void, Error> WriteField(const pivot::PivotCacheField& in, const PivotCacheFieldWritePlan* plan,
                                 std::optional<pivot::ParsedFormula>* parsed, const pivot::PivotCache& cache,
                                 bool date1904, ExcelHost host, pcd::Field* out) {
  if (!in.extra_attrs.empty() || !in.trailing_children_xml.empty() || (in.num_fmt_id && *in.num_fmt_id > 0xFFFFU)) {
    return NotWritable();
  }
  if (in.formula && (in.is_database_field || in.caption || !in.shared_items.empty() || in.shared_items_hints.present ||
                     in.field_group || !WriteFieldFormula(*in.formula, parsed, cache, host, out))) {
    return NotWritable();
  }
  out->flags = static_cast<std::uint8_t>((in.is_database_field ? pcd::kFieldDatabase : 0U) |
                                         (in.caption ? pcd::kFieldCaption : 0U));
  // A field built without a number format is written as General.
  out->num_fmt_id = static_cast<std::uint16_t>(in.num_fmt_id.value_or(0U));
  out->name = in.name;
  out->caption = in.caption;
  if (in.is_database_field || !in.shared_items.empty() || in.shared_items_hints.present) {
    pcd::ItemTable table;
    // A range field with no hints of its own or from its records keeps the schema defaults.
    const pivot::SharedItemsHints hints =
        shared_items_hints_to_write(in, plan, date1904).value_or(in.shared_items_hints);
    if (!WriteHints(hints, date1904, &table)) {
      return NotWritable();
    }
    if (plan != nullptr && plan->derived) {
      // A derived field lists the distinct record values its records index.
      pivot::PivotCacheField derived;
      derived.shared_items = plan->items;
      derived.shared_item_is_date = plan->item_is_date;
      if (!WriteItems(derived, date1904, &table)) {
        return NotWritable();
      }
    } else if (!WriteItems(in, date1904, &table)) {
      return NotWritable();
    }
    out->items = std::move(table);
  }
  if (in.field_group) {
    RETURN_IF_ERROR(WriteGroup(*in.field_group, cache, date1904, &out->grouping));
  }
  return Expected<void, Error>::Ok();
}

}  // namespace pivot_cache_bridge_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
