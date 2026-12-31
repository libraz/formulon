//
// The pivot cache records part (xl/pivotCache/pivotCacheRecordsN.bin),
// [MS-XLSB] PIVOTCACHERECORDS: BrtBeginPivotCacheRecords (193, u32 record
// count), one row per source row, BrtEndPivotCacheRecords (194).
// A row is not self-describing: each database field of the cache definition
// fixes its cell's layout, so decode and encode take the per-field kinds that
// `cell_kinds_of_cache_definition` derives from the definition part.
//
// Two row forms, chosen by the row's content:
//   * fixed: one BrtPCRRecord (33) holding every cell in field order;
//   * dynamic, exactly when a cell is not its field's fixed spelling (an inline error, a blank, or text in a
//     mixed number field):
//     BrtPCRRecordDt (34, empty) then one item record per field and no end
//     record: BrtPCDIIndex (26, u32), BrtPCDINumber (21, f64), BrtPCDIString
//     (24), BrtPCDIDatetime (25), BrtPCDIError (23, BErr byte) or
//     BrtPCDIMissing (20, empty).

#ifndef FORMULON_IO_XLSB_PIVOT_CACHE_RECORDS_H_
#define FORMULON_IO_XLSB_PIVOT_CACHE_RECORDS_H_

#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/xlsb/pivot_records_common.h"
#include "io/zip_reader.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace cache_records {

/// Layout of one record cell, fixed per database field by the definition.
enum class CellKind : std::uint8_t {
  kSharedIndex,  ///< u32 index into the field's shared items (`<x>`).
  kNumber,       ///< IEEE 754 double (`<n>`).
  kText,         ///< XLWideString (`<s>`).
  kDate,         ///< u16 year, u16 month, u8 day, u8 hour, u8 minute, u8 second (`<d>`).
  /// Field layout only: a number field whose item table admits inline errors or text beside fractional numbers;
  /// its cells are kNumber, kText or kError.
  kNumberMixedFraction,
  /// BErr byte (`<e>`), only in a kNumberMixed*, kNumberMixedFraction*, kTextMixed* or kText field; its row takes the
  /// dynamic form.
  kError,
  /// Field layouts only: a field without shared items holding numbers, text or dates beside blank source cells;
  /// its cells are the base kind or kMissing.
  kNumberOrBlank,
  kTextOrBlank,
  kDateOrBlank,
  kMissing,  ///< A blank source cell (`<m/>`), only in a *OrBlank or *MixedBlank / *MixedFractionBlank field; its row
             ///< is dynamic.
  /// Field layouts only: a number field without shared items that also holds text or errors (containsMixedTypes),
  /// integral numbers only; a row compacts to the number spelling, and a row with a text or error cell takes the
  /// dynamic form.
  kNumberMixed,
  kNumberMixedBlank,  ///< As kNumberMixed, with blank source cells too (its cells may also be kMissing).
  /// As kNumberMixedFraction, with blank source cells too (its cells may also be kMissing).
  kNumberMixedFractionBlank,
  /// Field layouts only: a field without shared items holding dates beside text or errors; a row compacts to the
  /// inline text spelling, and a row with a date, number, error or blank cell takes the dynamic form.
  kTextMixed,
  kTextMixedBlank,  ///< As kTextMixed, with blank source cells too (its cells may also be kMissing).
  /// Field layout only: a field without shared items holding dates beside numbers; a row compacts to the date
  /// spelling, and a row with a number cell takes the dynamic form.
  kDateMixed,
  kDateMixedBlank,  ///< As kDateMixed, with blank source cells too (its cells may also be kMissing).
  /// Field layout only: a field without shared items whose source cells are all blank; its cells are kMissing.
  kBlankOnly,
  /// BrtPCDIBoolean byte (`<b>`), only where kError may sit; its row takes the dynamic form.
  kBoolean,
};

/// A date cell: calendar day and wall-clock time to the second.
struct RecordDate {
  std::uint16_t year = 0;
  std::uint16_t month = 0;
  std::uint8_t day = 0;
  std::uint8_t hour = 0;
  std::uint8_t minute = 0;
  std::uint8_t second = 0;
};

/// One record cell; only the member matching `kind` is meaningful.
struct RecordCell {
  CellKind kind = CellKind::kSharedIndex;
  std::uint32_t index = 0;
  double number = 0.0;
  std::string text;
  RecordDate date;
  std::uint8_t error = 0;  ///< BErr code of a kError cell.
  bool boolean = false;    ///< Value of a kBoolean cell.
};

/// The whole part. The record count of the begin record is `rows.size()`.
struct PivotCacheRecordsDoc {
  std::vector<std::vector<RecordCell>> rows;
  /// Set on a stream that stops before its end, as Excel saves a cache at a record whose index does not read: the
  /// begin record names this count, `rows` are those before it, and no end record follows. Encode only.
  std::optional<std::uint32_t> stopped_count;
};

}  // namespace cache_records

/// Decodes a records part against `kinds` (one entry per database field).
/// Fails on any record other than 193, rows of 33 or 34 + items, 194 in that
/// order, a count that disagrees with the rows, a row whose width `kinds` does
/// not explain exactly, a dynamic row without an error, boolean or blank cell, or a
/// date that is not a calendar day and time.
Expected<cache_records::PivotCacheRecordsDoc, Error> decode_pivot_cache_records(
    ByteSpan part, const std::vector<cache_records::CellKind>& kinds);

/// Encodes `doc`; every row must hold exactly one cell of the matching kind
/// per entry of `kinds` (kNumber, kText or kError for kNumberMixed and kNumberMixedFraction, plus
/// kMissing for their Blank twins; kText, kDate, kNumber or kError for kTextMixed; kText, kDate, kError or
/// kMissing for kTextMixedBlank; kDate or kNumber for kDateMixed, plus kMissing for kDateMixedBlank; kMissing for
/// kBlankOnly; kText or kError for kText; kBoolean wherever kError may sit). Inverse of `decode_pivot_cache_records`
/// byte for byte.
Expected<std::vector<std::uint8_t>, Error> encode_pivot_cache_records(
    const cache_records::PivotCacheRecordsDoc& doc, const std::vector<cache_records::CellKind>& kinds);

/// Derives the record cell kinds from a cache definition part: one entry per
/// database field (BrtBeginPCDField byte 0 bit 0x04), in field order. A field
/// whose BrtBeginPCDFAtbl declares shared items indexes them; otherwise its
/// flags must name exactly one of date, text or number, with or without
/// blanks (the *OrBlank layouts), or be one of the measured mixed number shapes (kNumberMixed, kNumberMixedBlank,
/// kNumberMixedFraction, kNumberMixedFractionBlank), the measured mixed text-and-date shapes (kTextMixed,
/// kTextMixedBlank), dates beside numbers (kDateMixed, kDateMixedBlank), or blanks alone (kBlankOnly). Other mixed-type
/// inline cells are refused.
Expected<std::vector<cache_records::CellKind>, Error> cell_kinds_of_cache_definition(ByteSpan definition_part);

/// Serial of a date cell under the workbook's date system, computed as the
/// xlsx reader computes `<d v>`. In the 1900 system a time on 1900-01-00 is
/// that fraction of a day; the phantom 1900-02-29 is refused.
Expected<double, Error> record_date_serial(const cache_records::RecordDate& date, bool date1904);

/// The date cell naming `serial`; a serial `record_date_serial` does not
/// produce (a fraction of a second, a day outside its range) is refused.
Expected<cache_records::RecordDate, Error> record_date_from_serial(double serial, bool date1904);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PIVOT_CACHE_RECORDS_H_
