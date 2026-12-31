#include "io/xlsb/pivot_cache_records.h"

#include <cmath>
#include <cstddef>
#include <cstring>
#include <limits>
#include <string>
#include <utility>

#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "utils/date_time.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using cache_records::CellKind;
using cache_records::PivotCacheRecordsDoc;
using cache_records::RecordCell;
using cache_records::RecordDate;

constexpr const char* kContext = "context=xlsb_pivot_cache_records";

/// BrtBeginPCDField byte 0: set on a field the source range supplies (`databaseField`, default 1); clear on a
/// grouping-only field, which has no record cell.
constexpr std::uint8_t kPCDFieldDatabase = 0x04U;

/// BrtBeginPCDFAtbl flags, by the `sharedItems` attribute each mirrors. With no shared items, a field holding
/// only dates has fDateInField alone, only text fHasText, only numbers fNumField (fIntField too when integral);
/// fNonDates rides on the text and number shapes. A blank cell adds fHasBlank (and fSemiMixedTypes). Numbers beside
/// text or errors set the whole low byte to kAtblNumbersMixedFraction (fractional numbers among them) or, with
/// fIntField (integral numbers only), kAtblNumbersMixed; each has a blank twin (kAtblNumbersMixedFractionBlank,
/// kAtblNumbersMixedBlank) with fHasBlank. Text beside dates (errors beside either) sets kAtblTextMixed, with the
/// blank twin kAtblTextMixedBlank. Dates beside numbers set kAtblDatesMixed, with blanks kAtblDatesMixedBlank; blanks
/// alone kAtblBlankOnly. Other mixed-type inline cells are refused.
constexpr std::uint16_t kAtblSemiMixedTypes = 0x0001U;
constexpr std::uint16_t kAtblNonDates = 0x0002U;
constexpr std::uint16_t kAtblDateInField = 0x0004U;
constexpr std::uint16_t kAtblHasText = 0x0008U;
constexpr std::uint16_t kAtblHasBlank = 0x0010U;
constexpr std::uint16_t kAtblMixedTypes = 0x0020U;
constexpr std::uint16_t kAtblNumField = 0x0040U;
/// The shape bits: everything below fHasLongText / the min-max and always-set bits.
constexpr std::uint16_t kAtblShapeBits = 0x00FFU;
/// `containsMixedTypes="1" containsNumber="1"` with the other attributes at their defaults.
constexpr std::uint16_t kAtblNumbersMixedFraction =
    kAtblSemiMixedTypes | kAtblNonDates | kAtblHasText | kAtblMixedTypes | kAtblNumField;
constexpr std::uint16_t kAtblNumbersMixedFractionBlank = kAtblNumbersMixedFraction | kAtblHasBlank;
constexpr std::uint16_t kAtblIntField = 0x0080U;
constexpr std::uint16_t kAtblNumbersMixed = kAtblNumbersMixedFraction | kAtblIntField;
constexpr std::uint16_t kAtblNumbersMixedBlank = kAtblNumbersMixed | kAtblHasBlank;
/// `containsDate="1" containsMixedTypes="1"` with the other attributes at their defaults.
constexpr std::uint16_t kAtblTextMixed =
    kAtblSemiMixedTypes | kAtblNonDates | kAtblDateInField | kAtblHasText | kAtblMixedTypes;
constexpr std::uint16_t kAtblTextMixedBlank = kAtblTextMixed | kAtblHasBlank;
/// `containsSemiMixedTypes="0" containsDate="1" containsString="0" containsMixedTypes="1"`.
constexpr std::uint16_t kAtblDatesMixed = kAtblNonDates | kAtblDateInField | kAtblMixedTypes;
/// `containsDate="1" containsString="0" containsBlank="1" containsMixedTypes="1"`.
constexpr std::uint16_t kAtblDatesMixedBlank = kAtblDatesMixed | kAtblSemiMixedTypes | kAtblHasBlank;
/// `containsNonDate="0" containsString="0" containsBlank="1"`.
constexpr std::uint16_t kAtblBlankOnly = kAtblSemiMixedTypes | kAtblHasBlank;
/// u16 flags then u32 citems, the part of BrtBeginPCDFAtbl the kind needs.
constexpr std::size_t kAtblHeadBytes = 6;

constexpr std::size_t kCountBytes = 4;
constexpr std::size_t kDateBytes = 8;
constexpr std::size_t kErrorBytes = 1;
constexpr std::size_t kBooleanBytes = 1;

/// 1900-03-01, the first 1900-system serial past the phantom 1900-02-29.
constexpr double kFirstSerial = 1.0;

Error Corrupt(const char* message) {
  return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, message, kContext);
}

Error Unmeasured(const char* what, std::uint16_t record_id) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, std::string("unmeasured ") + what,
                    std::string(kContext) + " record_id=" + std::to_string(record_id));
}

/// The kind a field's non-blank, non-error cell takes.
CellKind ValueKindOf(CellKind field) {
  switch (field) {
    case CellKind::kNumberMixedFraction:
    case CellKind::kNumberMixedFractionBlank:
    case CellKind::kNumberOrBlank:
    case CellKind::kNumberMixed:
    case CellKind::kNumberMixedBlank:
      return CellKind::kNumber;
    case CellKind::kTextOrBlank:
    case CellKind::kTextMixed:
    case CellKind::kTextMixedBlank:
      return CellKind::kText;
    case CellKind::kDateOrBlank:
    case CellKind::kDateMixed:
    case CellKind::kDateMixedBlank:
      return CellKind::kDate;
    default:
      return field;
  }
}

bool AdmitsBlank(CellKind field) {
  return field == CellKind::kNumberOrBlank || field == CellKind::kTextOrBlank || field == CellKind::kDateOrBlank ||
         field == CellKind::kNumberMixedBlank || field == CellKind::kNumberMixedFractionBlank ||
         field == CellKind::kTextMixedBlank || field == CellKind::kDateMixedBlank || field == CellKind::kBlankOnly;
}

bool IsNumberMixed(CellKind field) {
  return field == CellKind::kNumberMixed || field == CellKind::kNumberMixedBlank ||
         field == CellKind::kNumberMixedFraction || field == CellKind::kNumberMixedFractionBlank;
}

bool IsTextMixed(CellKind field) {
  return field == CellKind::kTextMixed || field == CellKind::kTextMixedBlank;
}

/// Whether a cell of kind `cell` may sit in a field of kind `field`.
bool FitsField(CellKind cell, CellKind field) {
  if (cell == CellKind::kError || cell == CellKind::kBoolean) {
    return field == CellKind::kText || IsNumberMixed(field) || IsTextMixed(field);
  }
  if (cell == CellKind::kDate && IsTextMixed(field)) {
    return true;
  }
  if (cell == CellKind::kText && IsNumberMixed(field)) {
    return true;
  }
  if (cell == CellKind::kNumber && (field == CellKind::kDateMixed || field == CellKind::kDateMixedBlank ||
                                    field == CellKind::kTextMixed || field == CellKind::kTextMixedBlank)) {
    return true;
  }
  if (cell == CellKind::kMissing) {
    return AdmitsBlank(field);
  }
  return cell == ValueKindOf(field) && !AdmitsBlank(cell);
}

/// A calendar date and time, or a time with no day: 1900-01-00 at a time past midnight.
bool IsRecordDate(const RecordDate& date) {
  if (date.hour >= 24U || date.minute >= 60U || date.second >= 60U) {
    return false;
  }
  if (date.year == 1900U && date.month == 1U && date.day == 0U) {
    return date.hour != 0U || date.minute != 0U || date.second != 0U;
  }
  return date.month >= 1U && date.month <= 12U && date.day >= 1U &&
         date.day <= date_time::days_in_month(static_cast<int>(date.year), date.month);
}

Expected<CellKind, Error> KindOfAtbl(ByteSpan payload) {
  if (payload.size < kAtblHeadBytes) {
    return Corrupt("xlsb pivot cache field item table header is truncated");
  }
  const std::uint16_t flags = load_u16(payload.data);
  const std::uint32_t item_count = load_u32(payload.data + 2);
  if (item_count > 0U) {
    return CellKind::kSharedIndex;
  }
  if ((flags & kAtblShapeBits) == kAtblNumbersMixedFraction) {
    return CellKind::kNumberMixedFraction;
  }
  if ((flags & kAtblShapeBits) == kAtblNumbersMixedFractionBlank) {
    return CellKind::kNumberMixedFractionBlank;
  }
  if ((flags & kAtblShapeBits) == kAtblTextMixed) {
    return CellKind::kTextMixed;
  }
  if ((flags & kAtblShapeBits) == kAtblTextMixedBlank) {
    return CellKind::kTextMixedBlank;
  }
  if ((flags & kAtblShapeBits) == kAtblDatesMixed) {
    return CellKind::kDateMixed;
  }
  if ((flags & kAtblShapeBits) == kAtblDatesMixedBlank) {
    return CellKind::kDateMixedBlank;
  }
  if ((flags & kAtblShapeBits) == kAtblBlankOnly) {
    return CellKind::kBlankOnly;
  }
  if ((flags & kAtblShapeBits) == kAtblNumbersMixed) {
    return CellKind::kNumberMixed;
  }
  if ((flags & kAtblShapeBits) == kAtblNumbersMixedBlank) {
    return CellKind::kNumberMixedBlank;
  }
  const bool blank = (flags & kAtblHasBlank) != 0U;
  const auto shape =
      static_cast<std::uint16_t>(flags & (kAtblDateInField | kAtblHasText | kAtblMixedTypes | kAtblNumField));
  if (shape == kAtblDateInField && (flags & kAtblNonDates) == 0U) {
    return blank ? CellKind::kDateOrBlank : CellKind::kDate;
  }
  if (shape == kAtblHasText) {
    return blank ? CellKind::kTextOrBlank : CellKind::kText;
  }
  if (shape == kAtblNumField) {
    return blank ? CellKind::kNumberOrBlank : CellKind::kNumber;
  }
  return Corrupt("xlsb pivot cache field without shared items has an inline value shape that is not characterised");
}

Expected<RecordCell, Error> DecodeCell(ByteSpan& cursor, CellKind field) {
  // A fixed row holds no error and no blank, so a field's cell takes its value kind here.
  const CellKind kind = ValueKindOf(field);
  RecordCell cell;
  cell.kind = kind;
  switch (kind) {
    case CellKind::kSharedIndex: {
      ASSIGN_OR_RETURN(cell.index, read_u32(cursor));
      break;
    }
    case CellKind::kNumber: {
      ASSIGN_OR_RETURN(cell.number, read_finite_double(cursor));
      break;
    }
    case CellKind::kNumberMixedFraction:
    case CellKind::kNumberMixedFractionBlank:
    case CellKind::kNumberOrBlank:
    case CellKind::kNumberMixed:
    case CellKind::kNumberMixedBlank:
    case CellKind::kTextOrBlank:
    case CellKind::kTextMixed:
    case CellKind::kTextMixedBlank:
    case CellKind::kDateOrBlank:
    case CellKind::kDateMixed:
    case CellKind::kDateMixedBlank:
    case CellKind::kBlankOnly:
    case CellKind::kError:
    case CellKind::kBoolean:
    case CellKind::kMissing:
      return Corrupt("xlsb pivot cache records decoded against a cell-only kind");
    case CellKind::kText: {
      const std::uint8_t* start = cursor.data;
      ASSIGN_OR_RETURN(cell.text, read_xlwidestring(cursor));
      // A string the encoder would spell differently (a lone surrogate) cannot round trip.
      std::vector<std::uint8_t> respelt;
      emit_xlwidestring(respelt, cell.text);
      if (respelt.size() != static_cast<std::size_t>(cursor.data - start) ||
          std::memcmp(respelt.data(), start, respelt.size()) != 0) {
        return Corrupt("xlsb pivot cache record text does not round trip through UTF-8");
      }
      break;
    }
    case CellKind::kDate: {
      if (cursor.size < kDateBytes) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb pivot cache record date is truncated",
                          kContext);
      }
      cell.date.year = load_u16(cursor.data);
      cell.date.month = load_u16(cursor.data + 2);
      cell.date.day = cursor.data[4];
      cell.date.hour = cursor.data[5];
      cell.date.minute = cursor.data[6];
      cell.date.second = cursor.data[7];
      cursor.data += kDateBytes;
      cursor.size -= kDateBytes;
      if (!IsRecordDate(cell.date)) {
        return Corrupt("xlsb pivot cache record date is not a calendar date");
      }
      break;
    }
  }
  return cell;
}

Expected<void, Error> EncodeCell(std::vector<std::uint8_t>& dst, const RecordCell& cell) {
  switch (cell.kind) {
    case CellKind::kSharedIndex:
      emit_u32(dst, cell.index);
      break;
    case CellKind::kNumber:
      emit_double(dst, cell.number);
      break;
    case CellKind::kText:
      emit_xlwidestring(dst, cell.text);
      break;
    case CellKind::kDate:
      if (!IsRecordDate(cell.date)) {
        return refuse_write("XLSB pivot cache record date is not a calendar date");
      }
      emit_u16(dst, cell.date.year);
      emit_u16(dst, cell.date.month);
      emit_u8(dst, cell.date.day);
      emit_u8(dst, cell.date.hour);
      emit_u8(dst, cell.date.minute);
      emit_u8(dst, cell.date.second);
      break;
    case CellKind::kNumberMixedFraction:
    case CellKind::kNumberMixedFractionBlank:
    case CellKind::kNumberOrBlank:
    case CellKind::kNumberMixed:
    case CellKind::kNumberMixedBlank:
    case CellKind::kTextOrBlank:
    case CellKind::kTextMixed:
    case CellKind::kTextMixedBlank:
    case CellKind::kDateOrBlank:
    case CellKind::kDateMixed:
    case CellKind::kDateMixedBlank:
    case CellKind::kBlankOnly:
    case CellKind::kError:
    case CellKind::kBoolean:
    case CellKind::kMissing:
      return refuse_write("XLSB pivot cache record cell has no fixed-row spelling");
  }
  return Expected<void, Error>::Ok();
}

/// The cell of one item record in a dynamic row.
Expected<RecordCell, Error> DecodeItem(const XlsbRecord& item) {
  RecordCell cell;
  ByteSpan payload = item.payload;
  switch (item.type) {
    case pivot_records::kPCDIIndex:
      cell.kind = CellKind::kSharedIndex;
      break;
    case pivot_records::kPCDINumber:
      cell.kind = CellKind::kNumber;
      break;
    case pivot_records::kPCDIString:
      cell.kind = CellKind::kText;
      break;
    case pivot_records::kPCDIDatetime:
      cell.kind = CellKind::kDate;
      break;
    case pivot_records::kPCDIError:
      if (payload.size != kErrorBytes) {
        return Corrupt("xlsb pivot cache record error item is not one byte");
      }
      cell.kind = CellKind::kError;
      cell.error = payload.data[0];
      return cell;
    case pivot_records::kPCDIBoolean:
      if (payload.size != kBooleanBytes || payload.data[0] > 1U) {
        return Corrupt("xlsb pivot cache record boolean item is not one byte of 0 or 1");
      }
      cell.kind = CellKind::kBoolean;
      cell.boolean = payload.data[0] != 0U;
      return cell;
    case pivot_records::kPCDIMissing:
      if (payload.size != 0U) {
        return Corrupt("xlsb pivot cache record missing item carries a payload");
      }
      cell.kind = CellKind::kMissing;
      return cell;
    default:
      return Unmeasured("xlsb pivot cache dynamic record item", item.type);
  }
  auto value = DecodeCell(payload, cell.kind);
  if (!value || payload.size != 0U) {
    return Corrupt("xlsb pivot cache record item does not hold exactly its value");
  }
  return std::move(value.value());
}

/// The item records after a BrtPCRRecordDt, one per field.
Expected<std::vector<RecordCell>, Error> DecodeDynamicRow(ByteSpan& cursor, const std::vector<CellKind>& kinds) {
  std::vector<RecordCell> row;
  row.reserve(kinds.size());
  bool dynamic = false;
  for (const CellKind kind : kinds) {
    if (cursor.size == 0U) {
      return Corrupt("xlsb pivot cache dynamic record ends before its fields");
    }
    ASSIGN_OR_RETURN(const XlsbRecord item, read_record(cursor));
    ASSIGN_OR_RETURN(RecordCell cell, DecodeItem(item));
    if (!FitsField(cell.kind, kind)) {
      return Unmeasured("xlsb pivot cache dynamic record item for its field", item.type);
    }
    dynamic = dynamic || cell.kind != ValueKindOf(kind);
    row.push_back(std::move(cell));
  }
  // The encoder spells a row whose cells all take their field's fixed spelling in the fixed form.
  if (!dynamic) {
    return Unmeasured("xlsb pivot cache dynamic record without an error, boolean or blank item",
                      pivot_records::kPCRRecordDt);
  }
  return row;
}

Expected<void, Error> EncodeDynamicRow(std::vector<std::uint8_t>& out, const std::vector<RecordCell>& row,
                                       std::vector<std::uint8_t>& payload) {
  payload.clear();
  emit_record(out, pivot_records::kPCRRecordDt, payload);
  for (const RecordCell& cell : row) {
    payload.clear();
    std::uint16_t type = pivot_records::kPCDIMissing;
    switch (cell.kind) {
      case CellKind::kSharedIndex:
        type = pivot_records::kPCDIIndex;
        break;
      case CellKind::kNumber:
        type = pivot_records::kPCDINumber;
        break;
      case CellKind::kText:
        type = pivot_records::kPCDIString;
        break;
      case CellKind::kDate:
        type = pivot_records::kPCDIDatetime;
        break;
      case CellKind::kError:
        emit_u8(payload, cell.error);
        emit_record(out, pivot_records::kPCDIError, payload);
        continue;
      case CellKind::kBoolean:
        emit_u8(payload, cell.boolean ? 1U : 0U);
        emit_record(out, pivot_records::kPCDIBoolean, payload);
        continue;
      case CellKind::kMissing:
        emit_record(out, pivot_records::kPCDIMissing, payload);
        continue;
      default:
        return refuse_write("XLSB pivot cache record cell has no dynamic-row spelling");
    }
    RETURN_IF_ERROR(EncodeCell(payload, cell));
    emit_record(out, type, payload);
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<cache_records::PivotCacheRecordsDoc, Error> decode_pivot_cache_records(
    ByteSpan part, const std::vector<cache_records::CellKind>& kinds) {
  if (kinds.empty()) {
    return Corrupt("xlsb pivot cache records decoded against no database fields");
  }
  ByteSpan cursor = part;
  ASSIGN_OR_RETURN(const XlsbRecord begin, read_record(cursor));
  if (begin.type != pivot_records::kBeginPivotCacheRecords || begin.payload.size != kCountBytes) {
    return Corrupt("xlsb pivot cache records part does not open with its record count");
  }
  const std::uint32_t count = load_u32(begin.payload.data);
  PivotCacheRecordsDoc doc;
  bool ended = false;
  while (cursor.size > 0U) {
    if (ended) {
      return Corrupt("xlsb pivot cache records part carries records after its end");
    }
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    if (rec.type == pivot_records::kEndPivotCacheRecords) {
      if (rec.payload.size != 0U) {
        return Corrupt("xlsb pivot cache records end record carries a payload");
      }
      ended = true;
      continue;
    }
    if (rec.type == pivot_records::kPCRRecordDt) {
      if (rec.payload.size != 0U) {
        return Corrupt("xlsb pivot cache dynamic record carries a payload");
      }
      ASSIGN_OR_RETURN(std::vector<RecordCell> row, DecodeDynamicRow(cursor, kinds));
      doc.rows.push_back(std::move(row));
      continue;
    }
    if (rec.type != pivot_records::kPCRRecord) {
      return make_error(FormulonErrorCode::kIoXlsbUnknownRecord,
                        "xlsb pivot cache records part carries an unknown record",
                        std::string(kContext) + " record_id=" + std::to_string(rec.type));
    }
    ByteSpan row_bytes = rec.payload;
    std::vector<RecordCell> row;
    row.reserve(kinds.size());
    for (const CellKind kind : kinds) {
      auto cell = DecodeCell(row_bytes, kind);
      if (!cell) {
        if (cell.error().code == FormulonErrorCode::kIoXlsbRecordTruncated) {
          return Corrupt("xlsb pivot cache record is narrower than its field kinds");
        }
        return std::move(cell.error());
      }
      row.push_back(std::move(cell.value()));
    }
    if (row_bytes.size != 0U) {
      return Corrupt("xlsb pivot cache record is wider than its field kinds");
    }
    doc.rows.push_back(std::move(row));
  }
  if (!ended) {
    return Corrupt("xlsb pivot cache records part has no end record");
  }
  if (doc.rows.size() != count) {
    return Corrupt("xlsb pivot cache record count does not match its rows");
  }
  return doc;
}

Expected<std::vector<std::uint8_t>, Error> encode_pivot_cache_records(
    const cache_records::PivotCacheRecordsDoc& doc, const std::vector<cache_records::CellKind>& kinds) {
  if (static_cast<std::uint64_t>(doc.rows.size()) > std::numeric_limits<std::uint32_t>::max()) {
    return refuse_write("XLSB pivot cache holds more records than its count can name");
  }
  std::vector<std::uint8_t> out;
  emit_count_record(out, pivot_records::kBeginPivotCacheRecords,
                    doc.stopped_count ? *doc.stopped_count : doc.rows.size());
  std::vector<std::uint8_t> payload;
  for (const std::vector<RecordCell>& row : doc.rows) {
    if (row.size() != kinds.size()) {
      return refuse_write("XLSB pivot cache record does not hold one cell per database field");
    }
    bool dynamic = false;
    for (std::size_t i = 0; i < row.size(); ++i) {
      if (!FitsField(row[i].kind, kinds[i])) {
        return refuse_write("XLSB pivot cache record cell kind does not match its field");
      }
      dynamic = dynamic || row[i].kind != ValueKindOf(kinds[i]);
    }
    // A row holding a cell off its field's fixed spelling (an error, a blank, text in a number field) is written
    // item by item.
    if (dynamic) {
      RETURN_IF_ERROR(EncodeDynamicRow(out, row, payload));
      continue;
    }
    payload.clear();
    for (const RecordCell& cell : row) {
      RETURN_IF_ERROR(EncodeCell(payload, cell));
    }
    emit_record(out, pivot_records::kPCRRecord, payload);
  }
  if (!doc.stopped_count) {
    payload.clear();
    emit_record(out, pivot_records::kEndPivotCacheRecords, payload);
  }
  return out;
}

Expected<std::vector<cache_records::CellKind>, Error> cell_kinds_of_cache_definition(ByteSpan definition_part) {
  std::vector<CellKind> kinds;
  ByteSpan cursor = definition_part;
  bool in_field = false;
  bool database_field = false;
  bool atbl_seen = false;
  CellKind field_kind = CellKind::kSharedIndex;
  while (cursor.size > 0U) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(cursor));
    switch (rec.type) {
      case pivot_records::kBeginPCDField:
        if (in_field) {
          return Corrupt("xlsb pivot cache field opens inside another field");
        }
        if (rec.payload.size == 0U) {
          return Corrupt("xlsb pivot cache field header is truncated");
        }
        in_field = true;
        database_field = (rec.payload.data[0] & kPCDFieldDatabase) != 0U;
        atbl_seen = false;
        break;
      case pivot_records::kBeginPCDFAtbl: {
        if (!in_field || atbl_seen) {
          return Corrupt("xlsb pivot cache item table outside a field or repeated within one");
        }
        atbl_seen = true;
        if (database_field) {
          ASSIGN_OR_RETURN(field_kind, KindOfAtbl(rec.payload));
        }
        break;
      }
      case pivot_records::kEndPCDField:
        if (!in_field) {
          return Corrupt("xlsb pivot cache field end without a start");
        }
        if (database_field) {
          if (!atbl_seen) {
            return Corrupt("xlsb pivot cache database field has no item table");
          }
          kinds.push_back(field_kind);
        }
        in_field = false;
        break;
      default:
        // Everything else describes the cache, not the record layout.
        break;
    }
  }
  if (in_field) {
    return Corrupt("xlsb pivot cache definition ends inside a field");
  }
  if (kinds.empty()) {
    return Corrupt("xlsb pivot cache definition declares no database fields");
  }
  return kinds;
}

Expected<double, Error> record_date_serial(const cache_records::RecordDate& date, bool date1904) {
  if (!IsRecordDate(date)) {
    return Corrupt("xlsb pivot cache record date is not a calendar date");
  }
  const double seconds = static_cast<double>(date.hour) * 3600.0 + static_cast<double>(date.minute) * 60.0 +
                         static_cast<double>(date.second);
  // A time with no day is a serial under 1, which only the 1900 system has.
  if (date.day == 0U) {
    if (date1904) {
      return Corrupt("xlsb pivot cache record time with no day lies outside the 1904 serial range");
    }
    return seconds / static_cast<double>(date_time::kSecondsPerDay);
  }
  // Excel's calendar: 1900-01-01 is serial 1 and 1900-03-01 serial 61; the phantom 1900-02-29 is not a calendar date.
  const double day = date_time::serial_from_ymd(static_cast<int>(date.year), date.month, date.day, false);
  const double gap = date1904 ? date_time::kDate1904EpochGap : 0.0;
  if (day < kFirstSerial || day - gap < 0.0 || day > date_time::max_date_serial(false)) {
    return Corrupt("xlsb pivot cache record date lies outside the characterised serial range");
  }
  // The day plus the time as one 1900-system serial, then the 1904 shift: the xlsx `<d v>` arithmetic.
  return (day + seconds / static_cast<double>(date_time::kSecondsPerDay)) - gap;
}

Expected<cache_records::RecordDate, Error> record_date_from_serial(double serial, bool date1904) {
  if (!std::isfinite(serial)) {
    return refuse_write("XLSB pivot cache record date is not finite");
  }
  const double serial1900 = serial + (date1904 ? date_time::kDate1904EpochGap : 0.0);
  double day = std::floor(serial1900);
  long long seconds = std::llround((serial1900 - day) * static_cast<double>(date_time::kSecondsPerDay));
  if (seconds >= date_time::kSecondsPerDay) {
    day += 1.0;
    seconds -= date_time::kSecondsPerDay;
  }
  RecordDate date;
  if (!date1904 && day == 0.0 && seconds > 0) {
    date.year = 1900U;
    date.month = 1U;
    date.day = 0U;
  } else if (day < kFirstSerial || day > date_time::max_date_serial(false)) {
    return refuse_write("XLSB pivot cache record date lies outside the characterised serial range");
  } else {
    const date_time::YMD ymd = date_time::ymd_from_serial(day, false);
    date.year = static_cast<std::uint16_t>(ymd.y);
    date.month = static_cast<std::uint16_t>(ymd.m);
    date.day = static_cast<std::uint8_t>(ymd.d);
  }
  date.hour = static_cast<std::uint8_t>(seconds / 3600);
  date.minute = static_cast<std::uint8_t>(seconds / 60 % 60);
  date.second = static_cast<std::uint8_t>(seconds % 60);
  // A fraction of a second, or a serial the decode side would not reproduce, has no cell spelling.
  auto back = record_date_serial(date, date1904);
  if (!back || back.value() != serial) {
    return refuse_write("XLSB pivot cache record date is not a whole second");
  }
  return date;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
