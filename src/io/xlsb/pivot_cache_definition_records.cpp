#include "io/xlsb/pivot_cache_definition_records.h"

#include <algorithm>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>

#include "io/xlsb/frt_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {

namespace pivot_cache_definition {

std::size_t ItemRun::size() const {
  switch (type) {
    case RunType::kNumbers:
      return numbers.size();
    case RunType::kStrings:
      return strings.size();
    case RunType::kDates:
      return dates.size();
  }
  return 0U;
}

std::size_t ItemTable::item_count() const {
  std::size_t count = 0;
  for (const ItemEntry& entry : entries) {
    count += entry.is_run ? entry.run.size() : 1U;
  }
  return count;
}

}  // namespace pivot_cache_definition

namespace {

namespace pcd = pivot_cache_definition;
using pivot_records::kBeginPCD14;
using pivot_records::kBeginPCDCalcItems;
using pivot_records::kBeginPCDFAtbl;
using pivot_records::kBeginPCDFGroup;
using pivot_records::kBeginPCDField;
using pivot_records::kBeginPCDFields;
using pivot_records::kBeginPCDIRun;
using pivot_records::kBeginPCDSource;
using pivot_records::kBeginPCDSRange;
using pivot_records::kBeginPCDVersionInfo;
using pivot_records::kBeginPivotCacheDef;
using pivot_records::kBeginPNames;
using pivot_records::kBeginPRFItem;
using pivot_records::kDataSourceClean;
using pivot_records::kEndPCD14;
using pivot_records::kEndPCDCalcItems;
using pivot_records::kEndPCDFAtbl;
using pivot_records::kEndPCDFGDiscrete;
using pivot_records::kEndPCDField;
using pivot_records::kEndPCDFields;
using pivot_records::kEndPCDIRun;
using pivot_records::kEndPCDSource;
using pivot_records::kEndPCDSRange;
using pivot_records::kEndPCDVersionInfo;
using pivot_records::kEndPivotCacheDef;
using pivot_records::kEndPNames;
using pivot_records::kEndPNPair;
using pivot_records::kEndPRFItem;
using pivot_records::kPCDIAMissing;
using pivot_records::kPCDIANumber;
using pivot_records::kPCDIAString;
using pivot_records::kPCDIBoolean;
using pivot_records::kPCDIDatetime;
using pivot_records::kPCDIError;
using pivot_records::kPCDIIndex;
using pivot_records::kPCDIMissing;
using pivot_records::kPCDINumber;
using pivot_records::kPCDIString;
using pivot_records::kPCDRichInfo;
using pivot_records::kVersionInfoFeature;
using pivot_records::kVersionInfoFrtVersion;
using pivot_records::RawRecord;

/// BrtFRTBegin payloads Excel writes around BrtBeginPCD14 and the dataSourceClean record.
constexpr std::uint8_t kPcd14FrtVersion[] = {0x02, 0x0E, 0x00, 0x00};
constexpr std::uint8_t kDataSourceCleanFrtVersion[] = {0x54, 0x00, 0x02, 0x00};
constexpr std::uint8_t kRichInfoFrtVersion[] = {0x40, 0x00, 0x02, 0x00};
/// BrtPCDRichInfo flag byte: pivotIgnoreInvalidCache, set in every Excel save.
constexpr std::uint8_t kRichInfoIgnoreInvalidCache = 0x01U;
/// BrtBeginPCD14 payload of an `x14:pivotCacheDefinition` with no attributes.
constexpr std::size_t kPcd14Bytes = 9;

/// BrtBeginPivotCacheDef's refreshedVersion, minRefreshableVersion, createdVersion and flag bytes.
constexpr std::size_t kCacheHeadBytes = 4;
/// BrtBeginPivotCacheDef byte 16: the records relationship id follows, preceded by refreshedBy when that bit is set.
constexpr std::uint8_t kCacheRecordsRelPresent = 0x02U;
constexpr std::uint8_t kCacheRefreshedByPresent = 0x01U;
/// Excel leaves four unset bytes after the relationship id when refreshedBy is absent; they are read past, not
/// written.
constexpr std::size_t kNoRefreshedByTailSize = 4;
constexpr std::uint8_t kCacheKnownFlags =
    pcd::kCacheSaveDataEnableRefresh | pcd::kCacheRefreshOnLoad | pcd::kCacheInvalid;

/// BrtBeginPCDSource iSrcType of a worksheet source.
constexpr std::uint32_t kSourceWorksheet = 0;
/// BrtBeginPCDSRange flag bytes 0-2: byte 0 0x01 = a name follows instead of an RfX, byte 2 0x02 = a sheet name
/// follows; byte 1 is zero.
constexpr std::size_t kSRangeFlagBytes = 3;
constexpr std::uint8_t kSRangeName = 0x01U;
constexpr std::uint8_t kSRangeSheet = 0x02U;

/// BrtBeginPCDField: flag byte, zero byte, numFmtId (u16), 16 zero bytes, then the name.
constexpr std::size_t kFieldHeadBytes = 4;
constexpr std::size_t kFieldReservedBytes = 16;

/// A date as a shared item or run element: year and month (u16 each), then day, hour, minute and second (u8 each).
constexpr std::size_t kDateBytes = 8;
/// BrtBeginPCDIRun's element type (u16) and count (u32).
constexpr std::size_t kRunHeadBytes = 6;

constexpr std::uint16_t kAtblKnownFlags = pcd::kAtblSemiMixedTypesString | pcd::kAtblNonDate | pcd::kAtblDate |
                                          pcd::kAtblBlank | pcd::kAtblMixedTypes | pcd::kAtblNumber |
                                          pcd::kAtblInteger | pcd::kAtblMinMax | pcd::kAtblLongText | pcd::kAtblAlways;

/// Attribute block of BrtPCDIAString / BrtPCDIAMissing / BrtPCDIANumber: flag byte then five zero bytes.
constexpr std::size_t kItemAttributeBytes = 6;
constexpr std::uint8_t kItemKnownAttributes = pcd::kItemUnused | pcd::kItemFormula;

constexpr const char* kContext = "context=xlsb_pivot_cache_definition record_id=";

Error Corrupt(const char* message, std::uint16_t id) {
  return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, message, kContext + std::to_string(id));
}

Error Unknown(const char* message, std::uint16_t id) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, message, kContext + std::to_string(id));
}

Error Unmeasured(const char* what, std::uint16_t id) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord,
                    std::string("unmeasured xlsb pivot cache definition layout: ") + what,
                    kContext + std::to_string(id));
}

bool AllZero(const std::uint8_t* p, std::size_t n) {
  return std::all_of(p, p + n, [](std::uint8_t b) { return b == 0U; });
}

bool Equals(ByteSpan span, const std::uint8_t* expected, std::size_t n) {
  return span.size == n && std::equal(expected, expected + n, span.data);
}

RawRecord ToRaw(const XlsbRecord& rec) {
  return RawRecord{rec.type, std::vector<std::uint8_t>(rec.payload.data, rec.payload.data + rec.payload.size)};
}

/// The framed records of the part, walked in order.
class Records {
 public:
  explicit Records(std::vector<XlsbRecord> recs) : recs_(std::move(recs)) {}

  bool done() const { return pos_ == recs_.size(); }
  bool at(std::uint16_t type) const { return !done() && recs_[pos_].type == type; }
  bool at(std::uint16_t type, std::uint16_t next) const {
    return at(type) && pos_ + 1U < recs_.size() && recs_[pos_ + 1U].type == next;
  }
  const XlsbRecord& peek() const { return recs_[pos_]; }
  const XlsbRecord& take() { return recs_[pos_++]; }

  /// The payload of the next record, which must be `type`.
  Expected<ByteSpan, Error> expect(std::uint16_t type) {
    if (done()) {
      return Corrupt("xlsb pivot cache definition ends before an expected record", type);
    }
    if (!at(type)) {
      return Unknown("xlsb pivot cache definition has a record out of place", peek().type);
    }
    return take().payload;
  }

  /// The next record, which must be `type` with an empty payload.
  Expected<void, Error> expect_end(std::uint16_t type) {
    ASSIGN_OR_RETURN(const ByteSpan payload, expect(type));
    if (payload.size != 0U) {
      return Corrupt("xlsb pivot cache definition end record carries a payload", type);
    }
    return Expected<void, Error>::Ok();
  }

 private:
  std::vector<XlsbRecord> recs_;
  std::size_t pos_ = 0;
};

Expected<void, Error> ExpectConsumed(ByteSpan payload, std::uint16_t type) {
  if (payload.size != 0U) {
    return Corrupt("xlsb pivot cache definition record is longer than its layout", type);
  }
  return Expected<void, Error>::Ok();
}

/// Reads an 8-byte date; a short one refuses with the read error of the first field it cuts.
Expected<pcd::Date, Error> ReadDate(ByteSpan& payload) {
  if (payload.size < kDateBytes) {
    return read_out_of_range(payload.size < 4U ? 2U : 1U);
  }
  const std::uint8_t* const d = payload.data;
  pcd::Date date;
  date.year = load_u16(d);
  date.month = load_u16(d + 2);
  date.day = d[4];
  date.hour = d[5];
  date.minute = d[6];
  date.second = d[7];
  payload.data += kDateBytes;
  payload.size -= kDateBytes;
  return date;
}

/// Reads the attribute block that ends a BrtPCDIAString / BrtPCDIAMissing / BrtPCDIANumber.
Expected<std::uint8_t, Error> ReadItemAttributes(ByteSpan payload, std::uint16_t type) {
  if (payload.size != kItemAttributeBytes) {
    return Corrupt("xlsb pivot cache item attribute block has the wrong size", type);
  }
  const std::uint8_t flags = payload.data[0];
  if ((flags & ~kItemKnownAttributes) != 0 || !AllZero(payload.data + 1, 5U)) {
    return Unmeasured("shared item attribute bits", type);
  }
  return flags;
}

// BrtBeginPivotCacheDef: refreshedVersion, minRefreshableVersion, createdVersion (u8 each), flag byte,
// missingItemsLimit (u32), refreshedDate (double), presence byte, recordCount (u32), refreshedBy and the
// records relationship id (XLWideString each).
Expected<void, Error> DecodeHeader(ByteSpan p, pcd::Document* doc) {
  if (p.size < kCacheHeadBytes) {
    return read_out_of_range(1U);
  }
  doc->refreshed_version = p.data[0];
  doc->min_refreshable_version = p.data[1];
  doc->created_version = p.data[2];
  doc->flags = p.data[3];
  p.data += kCacheHeadBytes;
  p.size -= kCacheHeadBytes;
  if ((doc->flags & ~kCacheKnownFlags) != 0 || (doc->flags & pcd::kCacheEnableRefresh) == 0U) {
    return Unmeasured("cache definition flag bits", kBeginPivotCacheDef);
  }
  const bool save_data = (doc->flags & pcd::kCacheSaveData) != 0U;
  const bool invalid = (doc->flags & pcd::kCacheInvalid) != 0U;
  ASSIGN_OR_RETURN(doc->missing_items_limit, read_u32(p));
  ASSIGN_OR_RETURN(doc->refreshed_date, read_finite_double(p));
  ASSIGN_OR_RETURN(const std::uint8_t presence, read_u8(p));
  // A cache saved without its data names no records relationship; Excel's saves of one all carry a refreshedBy. An
  // invalid cache names its records here (a save that stopped at an unreadable record), in richInfo, or nowhere.
  const std::uint8_t rel_bits = presence & ~kCacheRefreshedByPresent;
  const bool rel_measured = rel_bits == (save_data && !invalid ? kCacheRecordsRelPresent : 0U) ||
                            (save_data && invalid && rel_bits == kCacheRecordsRelPresent);
  if (!rel_measured || (!save_data && (presence & kCacheRefreshedByPresent) == 0U)) {
    return Unmeasured("cache definition records relationship against saveData", kBeginPivotCacheDef);
  }
  const bool records_rel = rel_bits != 0U;
  ASSIGN_OR_RETURN(doc->record_count, read_u32(p));
  if ((presence & kCacheRefreshedByPresent) != 0U) {
    ASSIGN_OR_RETURN(std::string by, read_xlwidestring(p));
    doc->refreshed_by = std::move(by);
  }
  if (records_rel) {
    ASSIGN_OR_RETURN(doc->records_rel_id, read_xlwidestring(p));
  }
  if (!doc->refreshed_by) {
    if (p.size != 0U && p.size != kNoRefreshedByTailSize) {
      return Unmeasured("cache definition tail without refreshedBy", kBeginPivotCacheDef);
    }
    p.size = 0;
  }
  return ExpectConsumed(p, kBeginPivotCacheDef);
}

// BrtBeginPCDSource (iSrcType u32, connectionId u32) around BrtBeginPCDSRange (three flag bytes, the sheet name,
// then the name or the RfX range).
Expected<void, Error> DecodeSource(Records& recs, pcd::WorksheetSource* source) {
  ASSIGN_OR_RETURN(ByteSpan p, recs.expect(kBeginPCDSource));
  ASSIGN_OR_RETURN(const std::uint32_t source_type, read_u32(p));
  if (source_type != kSourceWorksheet) {
    return Unmeasured("non-worksheet cache source", kBeginPCDSource);
  }
  ASSIGN_OR_RETURN(source->connection_id, read_u32(p));
  RETURN_IF_ERROR(ExpectConsumed(p, kBeginPCDSource));

  ASSIGN_OR_RETURN(ByteSpan range, recs.expect(kBeginPCDSRange));
  if (range.size < kSRangeFlagBytes) {
    return Corrupt("xlsb pivot cache source range truncated", kBeginPCDSRange);
  }
  const bool named = range.data[0] == kSRangeName;
  const bool has_sheet = range.data[2] == kSRangeSheet;
  if ((range.data[0] != 0U && !named) || range.data[1] != 0U || (range.data[2] != 0U && !has_sheet) ||
      (!named && !has_sheet)) {
    return Unmeasured("cache source range flags (relationship id or a range with no sheet)", kBeginPCDSRange);
  }
  range.data += kSRangeFlagBytes;
  range.size -= kSRangeFlagBytes;
  if (has_sheet) {
    ASSIGN_OR_RETURN(source->sheet, read_xlwidestring(range));
  }
  if (named) {
    ASSIGN_OR_RETURN(source->name, read_xlwidestring(range));
    if (source->name.empty()) {
      return Corrupt("xlsb pivot cache source names an empty name", kBeginPCDSRange);
    }
  } else {
    ASSIGN_OR_RETURN(source->ref, read_rfx(range));
  }
  RETURN_IF_ERROR(ExpectConsumed(range, kBeginPCDSRange));
  RETURN_IF_ERROR(recs.expect_end(kEndPCDSRange));
  return recs.expect_end(kEndPCDSource);
}

// BrtBeginPCDIRun: element type (u16), count (u32), then `count` doubles, XLWideStrings or 8-byte dates.
Expected<pcd::ItemRun, Error> DecodeRun(ByteSpan p) {
  pcd::ItemRun run;
  if (p.size < kRunHeadBytes) {
    return read_out_of_range(p.size < 2U ? 2U : 4U);
  }
  const std::uint16_t type = load_u16(p.data);
  const std::uint32_t count = load_u32(p.data + 2);
  p.data += kRunHeadBytes;
  p.size -= kRunHeadBytes;
  // Every element takes at least four bytes; reject a count the payload cannot hold before reserving.
  if (count > p.size / 4U) {
    return Corrupt("xlsb pivot cache item run count exceeds its payload", kBeginPCDIRun);
  }
  switch (type) {
    case static_cast<std::uint16_t>(pcd::RunType::kNumbers):
      run.type = pcd::RunType::kNumbers;
      run.numbers.reserve(count);
      for (std::uint32_t i = 0; i < count; ++i) {
        ASSIGN_OR_RETURN(const double value, read_finite_double(p));
        run.numbers.push_back(value);
      }
      break;
    case static_cast<std::uint16_t>(pcd::RunType::kStrings):
      run.type = pcd::RunType::kStrings;
      run.strings.reserve(count);
      for (std::uint32_t i = 0; i < count; ++i) {
        ASSIGN_OR_RETURN(std::string text, read_xlwidestring(p));
        run.strings.push_back(std::move(text));
      }
      break;
    case static_cast<std::uint16_t>(pcd::RunType::kDates):
      run.type = pcd::RunType::kDates;
      run.dates.reserve(count);
      for (std::uint32_t i = 0; i < count; ++i) {
        ASSIGN_OR_RETURN(const pcd::Date date, ReadDate(p));
        run.dates.push_back(date);
      }
      break;
    default:
      return Unmeasured("shared item run element type", kBeginPCDIRun);
  }
  RETURN_IF_ERROR(ExpectConsumed(p, kBeginPCDIRun));
  return run;
}

Expected<pcd::Item, Error> DecodeItem(const XlsbRecord& rec) {
  pcd::Item item;
  ByteSpan p = rec.payload;
  switch (rec.type) {
    case kPCDIString: {
      item.type = pcd::ItemType::kString;
      ASSIGN_OR_RETURN(item.text, read_xlwidestring(p));
      RETURN_IF_ERROR(ExpectConsumed(p, rec.type));
      break;
    }
    case kPCDINumber: {
      item.type = pcd::ItemType::kNumber;
      ASSIGN_OR_RETURN(item.number, read_finite_double(p));
      RETURN_IF_ERROR(ExpectConsumed(p, rec.type));
      break;
    }
    case kPCDIAString: {
      item.type = pcd::ItemType::kAttributedString;
      ASSIGN_OR_RETURN(item.text, read_xlwidestring(p));
      ASSIGN_OR_RETURN(item.attributes, ReadItemAttributes(p, rec.type));
      break;
    }
    case kPCDIAMissing: {
      item.type = pcd::ItemType::kAttributedMissing;
      ASSIGN_OR_RETURN(item.attributes, ReadItemAttributes(p, rec.type));
      break;
    }
    case kPCDIANumber: {
      item.type = pcd::ItemType::kAttributedNumber;
      ASSIGN_OR_RETURN(item.number, read_finite_double(p));
      ASSIGN_OR_RETURN(item.attributes, ReadItemAttributes(p, rec.type));
      break;
    }
    case kPCDIMissing:
      item.type = pcd::ItemType::kMissing;
      RETURN_IF_ERROR(ExpectConsumed(p, rec.type));
      break;
    case kPCDIBoolean: {
      item.type = pcd::ItemType::kBoolean;
      ASSIGN_OR_RETURN(const std::uint8_t flag, read_u8(p));
      if (flag > 1U) {
        return Corrupt("xlsb pivot cache boolean item is neither 0 nor 1", rec.type);
      }
      item.boolean = flag != 0U;
      RETURN_IF_ERROR(ExpectConsumed(p, rec.type));
      break;
    }
    case kPCDIError: {
      item.type = pcd::ItemType::kError;
      ASSIGN_OR_RETURN(item.error, read_u8(p));
      RETURN_IF_ERROR(ExpectConsumed(p, rec.type));
      break;
    }
    case kPCDIDatetime: {
      item.type = pcd::ItemType::kDate;
      ASSIGN_OR_RETURN(item.date, ReadDate(p));
      RETURN_IF_ERROR(ExpectConsumed(p, rec.type));
      break;
    }
    default:
      return Unknown("xlsb pivot cache item table carries an unknown record", rec.type);
  }
  return item;
}

// BrtBeginPCDFAtbl: flags (u16), item count (u32), then min and max (double each) when kAtblMinMax is set.
Expected<pcd::ItemTable, Error> DecodeItemTable(Records& recs) {
  pcd::ItemTable table;
  ASSIGN_OR_RETURN(ByteSpan p, recs.expect(kBeginPCDFAtbl));
  ASSIGN_OR_RETURN(table.flags, read_u16(p));
  if ((table.flags & ~kAtblKnownFlags) != 0 || (table.flags & pcd::kAtblAlways) == 0) {
    return Unmeasured("shared items flag bits", kBeginPCDFAtbl);
  }
  ASSIGN_OR_RETURN(const std::uint32_t count, read_u32(p));
  if ((table.flags & pcd::kAtblMinMax) != 0) {
    ASSIGN_OR_RETURN(table.min, read_finite_double(p));
    ASSIGN_OR_RETURN(table.max, read_finite_double(p));
  }
  RETURN_IF_ERROR(ExpectConsumed(p, kBeginPCDFAtbl));

  while (!recs.done() && !recs.at(kEndPCDFAtbl)) {
    const XlsbRecord& rec = recs.take();
    pcd::ItemEntry entry;
    if (rec.type == kBeginPCDIRun) {
      entry.is_run = true;
      ASSIGN_OR_RETURN(entry.run, DecodeRun(rec.payload));
      RETURN_IF_ERROR(recs.expect_end(kEndPCDIRun));
    } else {
      ASSIGN_OR_RETURN(entry.item, DecodeItem(rec));
    }
    table.entries.push_back(std::move(entry));
  }
  RETURN_IF_ERROR(recs.expect_end(kEndPCDFAtbl));
  if (table.item_count() != count) {
    return Corrupt("xlsb pivot cache item count does not match its items", kBeginPCDFAtbl);
  }
  return table;
}

bool IsGroupingRecord(std::uint16_t type) {
  return (type >= kBeginPCDFGroup && type <= kEndPCDFGDiscrete) || type == kBeginPCDIRun || type == kEndPCDIRun ||
         type == kPCDIString || type == kPCDIIndex;
}

// Reads a u32 byte count and that many bytes (a PivotParsedFormula's cce/rgce or cb/rgcb).
Expected<std::vector<std::uint8_t>, Error> ReadCountedBytes(ByteSpan& p) {
  ASSIGN_OR_RETURN(const std::uint32_t size, read_u32(p));
  if (p.size < size) {
    return Corrupt("xlsb pivot cache field formula truncated", kBeginPCDField);
  }
  std::vector<std::uint8_t> out(p.data, p.data + size);
  p.data += size;
  p.size -= size;
  return out;
}

bool IsCalcItemRecord(std::uint16_t type) {
  return (type >= kBeginPCDCalcItems && type <= kEndPNPair) || type == kBeginPRFItem || type == kEndPRFItem;
}

// BrtBeginPCDField: flag byte, formula byte, numFmtId (u16), 16 zero bytes, name (XLWideString), the caption
// (XLWideString) when kFieldCaption is set, then for a calculated field its PivotParsedFormula (cce u32, rgce, cb
// u32, rgcb).
Expected<pcd::Field, Error> DecodeField(Records& recs) {
  pcd::Field field;
  ASSIGN_OR_RETURN(ByteSpan p, recs.expect(kBeginPCDField));
  if (p.size < kFieldHeadBytes) {
    return read_out_of_range(p.size < 2U ? 1U : 2U);
  }
  field.flags = p.data[0];
  const std::uint8_t formula = p.data[1];
  field.num_fmt_id = load_u16(p.data + 2);
  p.data += kFieldHeadBytes;
  p.size -= kFieldHeadBytes;
  if (p.size < kFieldReservedBytes) {
    return Corrupt("xlsb pivot cache field header truncated", kBeginPCDField);
  }
  // A calculated field is never a database field.
  const bool calculated = formula == pcd::kFieldFormula && field.flags == 0U;
  if ((field.flags & ~(pcd::kFieldDatabase | pcd::kFieldCaption)) != 0 || (formula != 0U && !calculated) ||
      !AllZero(p.data, kFieldReservedBytes)) {
    return Unmeasured("cache field header bits (SQL type, server field)", kBeginPCDField);
  }
  p.data += kFieldReservedBytes;
  p.size -= kFieldReservedBytes;
  ASSIGN_OR_RETURN(field.name, read_xlwidestring(p));
  if ((field.flags & pcd::kFieldCaption) != 0U) {
    ASSIGN_OR_RETURN(field.caption, read_xlwidestring(p));
  }
  if (calculated) {
    ASSIGN_OR_RETURN(field.formula_rgce, ReadCountedBytes(p));
    ASSIGN_OR_RETURN(field.formula_rgcb, ReadCountedBytes(p));
  }
  if (p.size != 0U) {
    return Unmeasured("cache field header tail after the name", kBeginPCDField);
  }

  if (recs.at(kBeginPCDFAtbl)) {
    ASSIGN_OR_RETURN(field.items, DecodeItemTable(recs));
  }
  if (recs.at(kBeginPCDFGroup)) {
    while (!recs.done() && !recs.at(kEndPCDField)) {
      if (!IsGroupingRecord(recs.peek().type)) {
        return Unknown("xlsb pivot cache field grouping carries an unknown record", recs.peek().type);
      }
      field.grouping.push_back(ToRaw(recs.take()));
    }
  }
  if (calculated && recs.at(kBeginPNames)) {
    while (!recs.done()) {
      const std::uint16_t type = recs.peek().type;
      if (!IsCalcItemRecord(type)) {
        return Unknown("xlsb pivot cache field names carry an unknown record", type);
      }
      field.names.push_back(ToRaw(recs.take()));
      if (type == kEndPNames) {
        break;
      }
    }
  }
  RETURN_IF_ERROR(recs.expect_end(kEndPCDField));
  return field;
}

// The calculated-item block, from BrtBeginPCDCalcItems through its BrtEndPCDCalcItems.
Expected<void, Error> DecodeCalcItems(Records& recs, std::vector<RawRecord>* out) {
  while (!recs.done()) {
    const std::uint16_t type = recs.peek().type;
    if (!IsCalcItemRecord(type)) {
      return Unknown("xlsb pivot cache calculated items carry an unknown record", type);
    }
    out->push_back(ToRaw(recs.take()));
    if (type == kEndPCDCalcItems) {
      return Expected<void, Error>::Ok();
    }
  }
  return Corrupt("xlsb pivot cache calculated items are not closed", kBeginPCDCalcItems);
}

// BrtFRTBegin (version) + `type` + BrtFRTEnd; returns the wrapped record's payload.
Expected<ByteSpan, Error> DecodeFrt(Records& recs, std::uint16_t type, const std::uint8_t* version,
                                    std::size_t version_size) {
  ASSIGN_OR_RETURN(const ByteSpan begin, recs.expect(kFrtBegin));
  if (!Equals(begin, version, version_size)) {
    return Unmeasured("future-record version", type);
  }
  return recs.expect(type);
}

// The version-info block in its own BrtFRTBegin/End: one or more feature records, each text kept whatever it says.
Expected<void, Error> DecodeVersionInfo(Records& recs, pcd::Document* doc) {
  ASSIGN_OR_RETURN(const ByteSpan begin,
                   DecodeFrt(recs, kBeginPCDVersionInfo, kVersionInfoFrtVersion.data(), kVersionInfoFrtVersion.size()));
  RETURN_IF_ERROR(ExpectConsumed(begin, kBeginPCDVersionInfo));
  do {
    ASSIGN_OR_RETURN(ByteSpan feature, recs.expect(kVersionInfoFeature));
    ASSIGN_OR_RETURN(const std::uint32_t feature_reserved, read_u32(feature));
    ASSIGN_OR_RETURN(std::string text, read_xlwidestring(feature));
    RETURN_IF_ERROR(ExpectConsumed(feature, kVersionInfoFeature));
    if (feature_reserved != 0U) {
      return Unmeasured("cache lastRefreshFeature layout", kVersionInfoFeature);
    }
    doc->last_refresh_features.push_back(std::move(text));
  } while (recs.at(kVersionInfoFeature));
  RETURN_IF_ERROR(recs.expect_end(kEndPCDVersionInfo));
  return recs.expect_end(kFrtEnd);
}

// The richInfo block in its own BrtFRTBegin/End.
Expected<void, Error> DecodeRichInfo(Records& recs, pcd::Document* doc) {
  ASSIGN_OR_RETURN(ByteSpan p, DecodeFrt(recs, kPCDRichInfo, kRichInfoFrtVersion, sizeof(kRichInfoFrtVersion)));
  ASSIGN_OR_RETURN(const std::uint32_t reserved, read_u32(p));
  if (reserved != 0U || p.size < kGuidBytes) {
    return Unmeasured("cache richInfo layout", kPCDRichInfo);
  }
  pcd::RichInfo rich;
  std::copy(p.data, p.data + kGuidBytes, rich.cache_guid.begin());
  p.data += kGuidBytes;
  p.size -= kGuidBytes;
  ASSIGN_OR_RETURN(const std::uint8_t flags, read_u8(p));
  if (flags != kRichInfoIgnoreInvalidCache) {
    return Unmeasured("cache richInfo flags", kPCDRichInfo);
  }
  ASSIGN_OR_RETURN(rich.records_rel_id, read_xlwidestring(p));
  RETURN_IF_ERROR(ExpectConsumed(p, kPCDRichInfo));
  RETURN_IF_ERROR(recs.expect_end(kFrtEnd));
  doc->rich = std::move(rich);
  return Expected<void, Error>::Ok();
}

void EmitDate(std::vector<std::uint8_t>& dst, const pcd::Date& date) {
  emit_u16(dst, date.year);
  emit_u16(dst, date.month);
  emit_u8(dst, date.day);
  emit_u8(dst, date.hour);
  emit_u8(dst, date.minute);
  emit_u8(dst, date.second);
}

void EmitItemAttributes(std::vector<std::uint8_t>& dst, std::uint8_t attributes) {
  emit_u8(dst, attributes);
  dst.insert(dst.end(), kItemAttributeBytes - 1U, 0U);
}

void EmitItemEntry(std::vector<std::uint8_t>& dst, const pcd::ItemEntry& entry) {
  std::vector<std::uint8_t> p;
  if (entry.is_run) {
    const pcd::ItemRun& run = entry.run;
    emit_u16(p, static_cast<std::uint16_t>(run.type));
    emit_u32(p, static_cast<std::uint32_t>(run.size()));
    switch (run.type) {
      case pcd::RunType::kNumbers:
        for (const double value : run.numbers) {
          emit_double(p, value);
        }
        break;
      case pcd::RunType::kStrings:
        for (const std::string& text : run.strings) {
          emit_xlwidestring(p, text);
        }
        break;
      case pcd::RunType::kDates:
        for (const pcd::Date& date : run.dates) {
          EmitDate(p, date);
        }
        break;
    }
    emit_record(dst, kBeginPCDIRun, p);
    emit_empty_record(dst, kEndPCDIRun);
    return;
  }
  const pcd::Item& item = entry.item;
  switch (item.type) {
    case pcd::ItemType::kString:
      emit_xlwidestring(p, item.text);
      emit_record(dst, kPCDIString, p);
      break;
    case pcd::ItemType::kNumber:
      emit_double(p, item.number);
      emit_record(dst, kPCDINumber, p);
      break;
    case pcd::ItemType::kAttributedString:
      emit_xlwidestring(p, item.text);
      EmitItemAttributes(p, item.attributes);
      emit_record(dst, kPCDIAString, p);
      break;
    case pcd::ItemType::kAttributedMissing:
      EmitItemAttributes(p, item.attributes);
      emit_record(dst, kPCDIAMissing, p);
      break;
    case pcd::ItemType::kAttributedNumber:
      emit_double(p, item.number);
      EmitItemAttributes(p, item.attributes);
      emit_record(dst, kPCDIANumber, p);
      break;
    case pcd::ItemType::kMissing:
      emit_record(dst, kPCDIMissing, p);
      break;
    case pcd::ItemType::kBoolean:
      emit_u8(p, item.boolean ? 1U : 0U);
      emit_record(dst, kPCDIBoolean, p);
      break;
    case pcd::ItemType::kError:
      emit_u8(p, item.error);
      emit_record(dst, kPCDIError, p);
      break;
    case pcd::ItemType::kDate:
      EmitDate(p, item.date);
      emit_record(dst, kPCDIDatetime, p);
      break;
  }
}

void EmitField(std::vector<std::uint8_t>& dst, const pcd::Field& field) {
  std::vector<std::uint8_t> p;
  emit_u8(p, field.flags);
  emit_u8(p, field.formula_rgce ? pcd::kFieldFormula : 0U);
  emit_u16(p, field.num_fmt_id);
  p.insert(p.end(), kFieldReservedBytes, 0U);
  emit_xlwidestring(p, field.name);
  if (field.caption) {
    emit_xlwidestring(p, *field.caption);
  }
  if (field.formula_rgce) {
    emit_cell_parsed_formula(p, *field.formula_rgce, field.formula_rgcb);
  }
  emit_record(dst, kBeginPCDField, p);
  if (field.items.has_value()) {
    const pcd::ItemTable& table = *field.items;
    p.clear();
    emit_u16(p, table.flags);
    emit_u32(p, static_cast<std::uint32_t>(table.item_count()));
    if ((table.flags & pcd::kAtblMinMax) != 0) {
      emit_double(p, table.min);
      emit_double(p, table.max);
    }
    emit_record(dst, kBeginPCDFAtbl, p);
    for (const pcd::ItemEntry& entry : table.entries) {
      EmitItemEntry(dst, entry);
    }
    emit_empty_record(dst, kEndPCDFAtbl);
  }
  emit_raw_records(dst, field.grouping);
  emit_raw_records(dst, field.names);
  emit_empty_record(dst, kEndPCDField);
}

}  // namespace

Expected<pivot_cache_definition::Document, Error> decode_pivot_cache_definition(ByteSpan bytes) {
  std::vector<XlsbRecord> framed;
  while (bytes.size > 0U) {
    ASSIGN_OR_RETURN(XlsbRecord rec, read_record(bytes));
    framed.push_back(rec);
  }
  Records recs(std::move(framed));
  pcd::Document doc;

  if (recs.at(kAcBegin)) {
    ASSIGN_OR_RETURN(const ByteSpan ac, recs.expect(kAcBegin));
    if (!is_acuid_begin(ac)) {
      return Unmeasured("revision-uid wrapper version", kAcBegin);
    }
    ASSIGN_OR_RETURN(const ByteSpan uid, recs.expect(kUid));
    if (uid.size != kGuidBytes) {
      return Corrupt("xlsb pivot cache uid is not a GUID", kUid);
    }
    std::array<std::uint8_t, kGuidBytes> guid{};
    std::copy(uid.data, uid.data + kGuidBytes, guid.begin());
    doc.uid = guid;
    RETURN_IF_ERROR(recs.expect_end(kAcEnd));
  }

  ASSIGN_OR_RETURN(const ByteSpan header, recs.expect(kBeginPivotCacheDef));
  RETURN_IF_ERROR(DecodeHeader(header, &doc));
  RETURN_IF_ERROR(DecodeSource(recs, &doc.source));

  ASSIGN_OR_RETURN(ByteSpan fields, recs.expect(kBeginPCDFields));
  ASSIGN_OR_RETURN(const std::uint32_t field_count, read_u32(fields));
  RETURN_IF_ERROR(ExpectConsumed(fields, kBeginPCDFields));
  while (!recs.done() && !recs.at(kEndPCDFields)) {
    ASSIGN_OR_RETURN(pcd::Field field, DecodeField(recs));
    doc.fields.push_back(std::move(field));
  }
  RETURN_IF_ERROR(recs.expect_end(kEndPCDFields));
  if (doc.fields.size() != field_count) {
    return Corrupt("xlsb pivot cache field count does not match its fields", kBeginPCDFields);
  }

  if (recs.at(kBeginPCDCalcItems)) {
    RETURN_IF_ERROR(DecodeCalcItems(recs, &doc.calculated_items));
  }
  if (recs.at(kFrtBegin, kBeginPCD14)) {
    ASSIGN_OR_RETURN(const ByteSpan pcd14, DecodeFrt(recs, kBeginPCD14, kPcd14FrtVersion, sizeof(kPcd14FrtVersion)));
    if (pcd14.size != kPcd14Bytes || !AllZero(pcd14.data, kPcd14Bytes)) {
      return Unmeasured("x14 cache definition attributes", kBeginPCD14);
    }
    RETURN_IF_ERROR(recs.expect_end(kEndPCD14));
    RETURN_IF_ERROR(recs.expect_end(kFrtEnd));
    doc.has_pcd14 = true;
  }
  if (recs.at(kFrtBegin, kBeginPCDVersionInfo)) {
    RETURN_IF_ERROR(DecodeVersionInfo(recs, &doc));
  }
  if (recs.at(kFrtBegin, kPCDRichInfo)) {
    RETURN_IF_ERROR(DecodeRichInfo(recs, &doc));
  }
  // A cache saved invalid is one with saved records; with rich records it names them only in richInfo.
  if (((doc.flags & pcd::kCacheInvalid) != 0U && (doc.flags & pcd::kCacheSaveData) == 0U) ||
      (doc.rich.has_value() && ((doc.flags & pcd::kCacheInvalid) == 0U || !doc.records_rel_id.empty()))) {
    return Unmeasured("cache definition invalid flag against richInfo", kBeginPivotCacheDef);
  }
  if (recs.at(kFrtBegin, kDataSourceClean)) {
    ASSIGN_OR_RETURN(const ByteSpan clean,
                     DecodeFrt(recs, kDataSourceClean, kDataSourceCleanFrtVersion, sizeof(kDataSourceCleanFrtVersion)));
    if (clean.size != 1U) {
      return Corrupt("xlsb pivot cache dataSourceClean is not one byte", kDataSourceClean);
    }
    doc.data_source_clean = clean.data[0];
    RETURN_IF_ERROR(recs.expect_end(kFrtEnd));
  }
  RETURN_IF_ERROR(recs.expect_end(kEndPivotCacheDef));
  if (!recs.done()) {
    return Unknown("xlsb pivot cache definition has records after its end", recs.peek().type);
  }
  return doc;
}

void emit_version_info_feature(std::vector<std::uint8_t>& out, std::string_view feature) {
  std::vector<std::uint8_t> p;
  emit_u32(p, 0U);
  emit_xlwidestring(p, feature);
  emit_record(out, kVersionInfoFeature, p);
}

void emit_version_info(std::vector<std::uint8_t>& out, const std::vector<std::string>& features) {
  emit_record(out, kFrtBegin, ByteSpan{kVersionInfoFrtVersion.data(), kVersionInfoFrtVersion.size()});
  emit_empty_record(out, kBeginPCDVersionInfo);
  for (const std::string& feature : features) {
    emit_version_info_feature(out, feature);
  }
  emit_empty_record(out, kEndPCDVersionInfo);
  emit_empty_record(out, kFrtEnd);
}

std::vector<std::uint8_t> encode_pivot_cache_definition(const pivot_cache_definition::Document& doc) {
  std::vector<std::uint8_t> out;
  std::vector<std::uint8_t> p;
  if (doc.uid.has_value()) {
    emit_acuid(out, kAcUidBeginPayload, *doc.uid);
  }

  emit_u8(p, doc.refreshed_version);
  emit_u8(p, doc.min_refreshable_version);
  emit_u8(p, doc.created_version);
  emit_u8(p, doc.flags);
  emit_u32(p, doc.missing_items_limit);
  emit_double(p, doc.refreshed_date);
  const bool records_rel = (doc.flags & pcd::kCacheSaveData) != 0U &&
                           ((doc.flags & pcd::kCacheInvalid) == 0U || (!doc.rich && !doc.records_rel_id.empty()));
  emit_u8(p, static_cast<std::uint8_t>((records_rel ? kCacheRecordsRelPresent : 0U) |
                                       (doc.refreshed_by.has_value() ? kCacheRefreshedByPresent : 0U)));
  emit_u32(p, doc.record_count);
  if (doc.refreshed_by.has_value()) {
    emit_xlwidestring(p, *doc.refreshed_by);
  }
  if (records_rel) {
    emit_xlwidestring(p, doc.records_rel_id);
  }
  emit_record(out, kBeginPivotCacheDef, p);

  p.clear();
  emit_u32(p, kSourceWorksheet);
  emit_u32(p, doc.source.connection_id);
  emit_record(out, kBeginPCDSource, p);
  const bool named = !doc.source.name.empty();
  const bool has_sheet = !doc.source.sheet.empty();
  p.clear();
  emit_u8(p, named ? kSRangeName : 0U);
  emit_u8(p, 0U);
  emit_u8(p, has_sheet ? kSRangeSheet : 0U);
  if (has_sheet) {
    emit_xlwidestring(p, doc.source.sheet);
  }
  if (named) {
    emit_xlwidestring(p, doc.source.name);
  } else {
    emit_rfx(p, doc.source.ref);
  }
  emit_record(out, kBeginPCDSRange, p);
  emit_empty_record(out, kEndPCDSRange);
  emit_empty_record(out, kEndPCDSource);

  emit_count_record(out, kBeginPCDFields, doc.fields.size());
  for (const pcd::Field& field : doc.fields) {
    EmitField(out, field);
  }
  emit_empty_record(out, kEndPCDFields);

  emit_raw_records(out, doc.calculated_items);
  if (doc.has_pcd14) {
    emit_record(out, kFrtBegin, ByteSpan{kPcd14FrtVersion, sizeof(kPcd14FrtVersion)});
    p.assign(kPcd14Bytes, 0U);
    emit_record(out, kBeginPCD14, p);
    emit_empty_record(out, kEndPCD14);
    emit_empty_record(out, kFrtEnd);
  }
  if (!doc.last_refresh_features.empty()) {
    emit_version_info(out, doc.last_refresh_features);
  }
  if (doc.rich.has_value()) {
    emit_record(out, kFrtBegin, ByteSpan{kRichInfoFrtVersion, sizeof(kRichInfoFrtVersion)});
    p.clear();
    emit_u32(p, 0U);
    p.insert(p.end(), doc.rich->cache_guid.begin(), doc.rich->cache_guid.end());
    emit_u8(p, kRichInfoIgnoreInvalidCache);
    emit_xlwidestring(p, doc.rich->records_rel_id);
    emit_record(out, kPCDRichInfo, p);
    emit_empty_record(out, kFrtEnd);
  }
  if (doc.data_source_clean.has_value()) {
    emit_record(out, kFrtBegin, ByteSpan{kDataSourceCleanFrtVersion, sizeof(kDataSourceCleanFrtVersion)});
    p.assign(1U, *doc.data_source_clean);
    emit_record(out, kDataSourceClean, p);
    emit_empty_record(out, kFrtEnd);
  }
  emit_empty_record(out, kEndPivotCacheDef);
  return out;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
