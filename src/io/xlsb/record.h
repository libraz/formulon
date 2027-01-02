//
// MS-XLSB record framing primitives.
//
// XLSB binary parts are sequences of records, each laid out as:
//
//   * record-type     — 1 or 2 bytes. The MSB of each byte signals
//                       continuation. Up to two bytes total, encoding a
//                       14-bit type id (per [MS-XLSB] §2.1.4).
//   * payload-size    — 1 to 4 bytes, MSB-continuation as well, encoding
//                       a 28-bit unsigned size.
//   * payload         — `size` raw bytes of body, type-specific.
//
// The Reader walks the byte stream record-by-record, dispatches on
// `type`, and forwards the `payload` slice to a per-record decoder.
// This module keeps the parsing primitives ([MS-XLSB] §2.5 dispatches —
// "varint type", "varint size", "RkNumber", "XLWideString",
// "XLNullableWideString") in one place so the per-record decoders don't
// each re-derive them.
//
// Design references:
//   * [MS-XLSB] §2.1 (Record framing) and §2.5.121 (RkNumber)

#ifndef FORMULON_IO_XLSB_RECORD_H_
#define FORMULON_IO_XLSB_RECORD_H_

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string>
#include <vector>

#include "io/zip_reader.h"
#include "merge_range.h"
#include "utils/a1_ref.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Error context string shared by every XLSB reader failure.
inline constexpr const char* kReadXlsbContext = "context=xlsb_reader";

/// One framed XLSB record.
///
///   * `type`     — decoded record-type id (`BrtCellReal`, etc.). The
///                  enum `XlsbRecordType` lists every record the
///                  reader dispatches on; unknown ids are surfaced as
///                  the raw integer.
///   * `payload`  — non-owning view into the record body. Lifetime is
///                  the same as the underlying `ByteSpan` passed to
///                  `read_record`; the reader will make a copy if it
///                  needs to outlive the parse loop.
struct XlsbRecord {
  std::uint16_t type;
  ByteSpan payload;
};

/// The subset of record types the reader consumes. Numeric ids come
/// from [MS-XLSB] §2.4.x; record types not in this enum still flow
/// through `read_record` (they're simply not dispatched on).
///
/// Keeping the enum minimal is intentional: the rest of the binary
/// surface lands as it becomes Reader-relevant. Anything unrecognised
/// is a no-op for the dispatch loop today; the per-part decoder
/// signals "skip" by reading the payload length and stepping over.
enum class XlsbRecordType : std::uint16_t {
  // Cell records.
  BrtRowHdr = 0,        ///< Row metadata; precedes a run of cell records.
  BrtCellBlank = 1,     ///< Blank cell (still carries column index).
  BrtCellRk = 2,        ///< RK-encoded numeric cell.
  BrtCellError = 3,     ///< Error-literal cell.
  BrtCellBool = 4,      ///< Boolean-literal cell.
  BrtCellReal = 5,      ///< IEEE 754 double-literal cell.
  BrtCellSt = 6,        ///< Inline-string cell.
  BrtCellIsst = 7,      ///< Cell referencing the SST.
  BrtFmlaString = 8,    ///< Formula cell with text result.
  BrtFmlaNum = 9,       ///< Formula cell with numeric result.
  BrtFmlaBool = 10,     ///< Formula cell with boolean result.
  BrtFmlaError = 11,    ///< Formula cell with error result.
  BrtSSTItem = 19,      ///< One entry of the shared-string table.
  BrtCellMeta = 49,     ///< Cell metadata index (for dynamic-array anchors).
  BrtValueMeta = 50,    ///< Value metadata index (for rich-value errors); precedes a cell record.
  BrtColInfo = 60,      ///< Column width / visibility / outline span.
  BrtCellRString = 62,  ///< Rich-string cell, a RichStr in place of an SST index.
  BrtMergeCell = 176,   ///< One merged-cell rectangle.
  BrtHLink = 494,       ///< One hyperlink rectangle plus relationship/text fields.

  // Container records (begin/end markers).
  BrtBeginSheet = 129,       ///< Start of a worksheet stream.
  BrtEndSheet = 130,         ///< End of a worksheet stream.
  BrtBeginBook = 131,        ///< Start of the workbook stream.
  BrtEndBook = 132,          ///< End of the workbook stream.
  BrtBeginWsViews = 133,     ///< Start of worksheet-view collection.
  BrtEndWsViews = 134,       ///< End of worksheet-view collection.
  BrtBeginWsView = 137,      ///< One worksheet view.
  BrtEndWsView = 138,        ///< End of one worksheet view.
  BrtPane = 151,             ///< Split or frozen panes for a worksheet view.
  BrtSel = 152,              ///< One pane's selection within a worksheet view.
  BrtWbProp = 153,           ///< Workbook properties, including the date system.
  BrtBeginBundleShs = 143,   ///< Start of the sheet-bundle list.
  BrtEndBundleShs = 144,     ///< End of the sheet-bundle list.
  BrtBeginSheetData = 145,   ///< Start of `<sheetData>` equivalent.
  BrtEndSheetData = 146,     ///< End of `<sheetData>` equivalent.
  BrtWsProp = 147,           ///< Worksheet properties.
  BrtWsDim = 148,            ///< Bounding range of non-empty worksheet cells.
  BrtBundleSh = 156,         ///< One entry in the sheet-bundle list.
  BrtBeginSst = 159,         ///< Start of the shared-string table.
  BrtEndSst = 160,           ///< End of the shared-string table.
  BrtBeginMergeCells = 177,  ///< Start of the merged-cell collection.
  BrtEndMergeCells = 178,    ///< End of the merged-cell collection.
  BrtBeginColInfos = 390,    ///< Start of the column-layout record collection.
  BrtEndColInfos = 391,      ///< End of the column-layout record collection.

  // Defined-name / future-function-name table (workbook globals).
  BrtName = 39,  ///< One `<definedName>`-equivalent, incl. hidden
                 ///< `_xlfn.*` / `_xlpm.*` future-function and LET/LAMBDA
                 ///< parameter name entries referenced by `PtgName`.

  // Supporting-book table (workbook globals). The records between
  // `BrtBeginExternals` and `BrtEndExternals` list, in order, every book
  // a qualified reference can name; `BrtExternSheet`'s `iSupBook` is a
  // 0-based index into that list. The list is *not* guaranteed to start
  // with `BrtSupSelf`: a workbook whose only qualified references are
  // cross-workbook carries no self entry at all, so index 0 is then an
  // external book. Deciding internal-vs-external from the index alone
  // rebinds such a reference to a same-numbered local sheet.
  BrtBeginExternals = 353,  ///< Start of the supporting-book list.
  BrtEndExternals = 354,    ///< End of the supporting-book list.
  BrtSupBookSrc = 355,      ///< Another workbook, named by its externalLink rel id.
  BrtSupAddin = 667,        ///< An add-in function library.
  BrtSupAddinName = 361,    ///< One add-in function name as an XLWideString.
  BrtSupSelf = 357,         ///< This workbook.
  BrtSupSame = 358,         ///< The same book as the preceding entry.
  /// Sheet-name table of the preceding supporting book: `count(u32)`
  /// then `count` XLWideStrings. Appears both in `xl/workbook.bin` and
  /// in an external link part, where it names the sheets a cached
  /// `sheetId` indexes.
  BrtSupTabs = 359,

  // External link part (`xl/externalLinks/externalLink<N>.bin`): the
  // supporting workbook's defined names and the cell values Excel cached
  // the last time it could read that workbook. Layout follows Excel-365 output with
  // the equivalent `.xlsx` package as the reference; see `xlsb/external_link_reader.cpp`.
  BrtBeginExternalBook = 360,  ///< Opens the part; carries the link's rel id.
  BrtEndExternalBook = 588,    ///< Closes the part.
  BrtExternNameStart = 577,    ///< One supporting-workbook defined name.
  BrtExternNameFmla = 585,     ///< That name's target, as a Ptg stream.
  BrtExternNameEnd = 587,      ///< Closes a defined name.
  BrtBeginExternTable = 363,   ///< Opens one cached sheet; carries its `sheetId`.
  BrtEndExternTable = 364,     ///< Closes a cached sheet.
  BrtExternRowHdr = 366,       ///< Row index of the cached cells that follow.
  BrtExternCellReal = 368,     ///< Cached numeric cell.
  BrtExternCellBool = 369,     ///< Cached boolean cell.
  BrtExternCellError = 370,    ///< Cached error cell.
  BrtExternCellString = 371,   ///< Cached text cell.

  // ExternSheet table (workbook globals): resolves a `PtgRef3d` /
  // `PtgArea3d` `ixti` to a `(iSupBook, itabFirst, itabLast)` triple.
  // Within one book, `itabFirst == itabLast` is a single-sheet qualified
  // reference and `itabFirst != itabLast` a genuine 3-D range (e.g.
  // `Sheet1:Sheet3`); `itabFirst == -2` marks an entry that names no
  // sheet at all, which is what a `PtgNameX` book-scope name uses.
  BrtExternSheet = 362,

  // Array-formula body: the real Ptg tokens for a CSE / dynamic-array
  // formula. The formula-result "shell" record at the array's anchor
  // cell carries a `PtgExp` placeholder instead of the real tokens; this
  // record supplies them, keyed by the anchor's `(row, col)` via its
  // leading `RfX` (row/col range).
  BrtArrFmla = 426,
  /// Shared-formula body: `RfX` (the group's range) + CellParsedFormula
  /// whose `PtgRefN` / `PtgAreaN` offsets resolve against each member. Every
  /// member, the master included, holds a lone `PtgExp` naming the range's
  /// first row.
  BrtShrFmla = 427,
  /// What-If data table over a result range; precedes the anchor cell's
  /// plain value record (TABLECELL). No result cell carries a formula.
  BrtTable = 428,
  BrtWsFmtInfo = 485,  ///< Default row/column formatting for a worksheet.

  // Styles (`xl/styles.bin`): custom number formats and the font / fill
  // / border / xf tables `iStyleRef` (in the per-cell header) indexes
  // into.
  BrtFmt = 44,                 ///< Custom `<numFmt>` (id + format string).
  BrtFont = 43,                ///< One `<font>` entry.
  BrtFill = 45,                ///< One `<fill>` entry.
  BrtBorder = 46,              ///< One `<border>` entry.
  BrtXF = 47,                  ///< One `<xf>` entry (cellXfs or cellStyleXfs).
  BrtBeginCellStyleXFs = 626,  ///< Start of the `<cellStyleXfs>` table.
  BrtEndCellStyleXFs = 627,    ///< End of the `<cellStyleXfs>` table.
  BrtBeginCellXFs = 617,       ///< Start of the `<cellXfs>` table.
  BrtEndCellXFs = 618,         ///< End of the `<cellXfs>` table.
};

/// `BrtBeginExternTable`'s flag byte after `sheetId`: the cached sheet's last refresh failed (`refreshError`).
inline constexpr std::uint8_t kExternTableRefreshError = 0x01U;

/// Reads one framed record from `cursor`. On success `cursor` advances
/// past the record (header + payload); on failure `cursor` is left in
/// an unspecified state.
///
/// Errors:
///   * `kIoXlsbRecordTruncated` — the record header or payload would
///                                 overrun the underlying buffer.
Expected<XlsbRecord, Error> read_record(ByteSpan& cursor);

/// Little-endian loads from, and stores to, a raw buffer; the caller
/// guarantees the bytes exist.
inline std::uint32_t load_u32(const std::uint8_t* p) {
  return static_cast<std::uint32_t>(p[0]) | (static_cast<std::uint32_t>(p[1]) << 8) |
         (static_cast<std::uint32_t>(p[2]) << 16) | (static_cast<std::uint32_t>(p[3]) << 24);
}

inline std::uint32_t load_u24(const std::uint8_t* p) {
  return static_cast<std::uint32_t>(p[0]) | (static_cast<std::uint32_t>(p[1]) << 8) |
         (static_cast<std::uint32_t>(p[2]) << 16);
}

inline std::uint16_t load_u16(const std::uint8_t* p) {
  return static_cast<std::uint16_t>(p[0] | (p[1] << 8));
}

inline double load_f64(const std::uint8_t* p) {
  double v = 0;
  std::memcpy(&v, p, sizeof(v));
  return v;
}

inline void store_u32(std::uint8_t* p, std::uint32_t v) {
  for (int i = 0; i < 4; ++i) {
    p[i] = static_cast<std::uint8_t>(v >> (8 * i));
  }
}

inline void store_u16(std::uint8_t* p, std::uint16_t v) {
  p[0] = static_cast<std::uint8_t>(v);
  p[1] = static_cast<std::uint8_t>(v >> 8);
}

/// The `kIoXlsbRecordTruncated` error a fixed-width read of `width` bytes (1, 2, 4 or 8) gives when the bytes are
/// not there; a decoder that bounds a whole record at once reports a short one with it.
Error read_out_of_range(std::size_t width);

/// Reads a raw 8-bit unsigned integer; advances `cursor`. Returns
/// `kIoXlsbRecordTruncated` when the buffer is empty.
Expected<std::uint8_t, Error> read_u8(ByteSpan& cursor);

/// Reads a little-endian 16-bit unsigned integer; advances `cursor`.
Expected<std::uint16_t, Error> read_u16(ByteSpan& cursor);

/// Reads a little-endian 32-bit unsigned integer; advances `cursor`.
Expected<std::uint32_t, Error> read_u32(ByteSpan& cursor);

/// Takes the next `n` bytes of `cursor` into `*out` and advances past them.
/// Returns false, leaving `cursor` untouched, when fewer than `n` remain.
inline bool take_span(ByteSpan& cursor, std::size_t n, ByteSpan* out) {
  if (n > cursor.size) {
    return false;
  }
  *out = ByteSpan{cursor.data, n};
  cursor.data += n;
  cursor.size -= n;
  return true;
}

/// Takes a u32 count and that many bytes into `*out`. Returns false, leaving
/// `cursor` untouched, when the count or the bytes are missing.
inline bool take_counted_span(ByteSpan& cursor, ByteSpan* out) {
  ByteSpan probe = cursor;
  auto n = read_u32(probe);
  if (!n || !take_span(probe, n.value(), out)) {
    return false;
  }
  cursor = probe;
  return true;
}

/// Reads an `RfX` rectangle (rwFirst, rwLast, colFirst, colLast as u32);
/// advances `cursor`. The bounds are not validated.
Expected<MergeRange, Error> read_rfx(ByteSpan& cursor);

/// True when `r` is ordered (first <= last on both axes) and lies inside the
/// Excel grid.
inline bool in_grid(const MergeRange& r) {
  return r.first_row <= r.last_row && r.first_col <= r.last_col && r.last_row < a1::kMaxRows &&
         r.last_col < a1::kMaxCols;
}

/// Reads a little-endian IEEE 754 64-bit double; advances `cursor`.
Expected<double, Error> read_double(ByteSpan& cursor);

/// A stored number that feeds computation or layout. NaN and the infinities are a state Excel does not save: they
/// fail with kIoXlsbUnknownRecord, so the part takes the reader's path for any other unsampled record and its bytes
/// are kept. A stored number nothing computes with keeps its bits and does not come here.
Expected<double, Error> require_finite(double value);

/// `read_double` checked by `require_finite`, for a field that is always used.
Expected<double, Error> read_finite_double(ByteSpan& cursor);

/// Appends `units` UTF-16LE code units at `data` (which must hold `units * 2`
/// bytes) to `*out` as UTF-8. Surrogate pairs are joined; a lone surrogate
/// passes through as its own code point.
void append_utf16le_as_utf8(const std::uint8_t* data, std::uint32_t units, std::string* out);

/// Decodes `units` UTF-16LE code units at `cursor` and appends them to `*out`
/// as UTF-8, advancing `cursor`. Returns false, leaving both untouched, when
/// fewer than `units` code units remain.
bool read_utf16_units(ByteSpan& cursor, std::uint32_t units, std::string* out);

/// Reads an `XLWideString` ([MS-XLSB] §2.5.166): a 32-bit length-prefix
/// followed by `length` UCS-2 little-endian code units. The returned
/// string is UTF-8 encoded. Lone surrogates are passed through as if
/// they were proper BMP code points (best-effort decode); this matches
/// what Excel emits in practice on round-trips of malformed inputs.
Expected<std::string, Error> read_xlwidestring(ByteSpan& cursor);

/// Reads a wide string with a u16 length, the BrtDXF flavour of `XLWideString`.
Expected<std::string, Error> read_short_widestring(ByteSpan& cursor);

/// Reads an `XLNullableWideString` ([MS-XLSB] §2.5.167): identical to
/// `XLWideString` except the special length value `0xFFFFFFFF` denotes
/// a null string and decodes to the empty string.
Expected<std::string, Error> read_xlnullablewidestring(ByteSpan& cursor);

/// The field reads above for a decoder that stops at its first error: each returns false after storing the error here,
/// so a decode step costs one test instead of an `Expected` per field. The entry point returns `take_error()`.
class FieldReader {
 public:
  bool u8(ByteSpan& cursor, std::uint8_t* out);
  bool u16(ByteSpan& cursor, std::uint16_t* out);
  bool u32(ByteSpan& cursor, std::uint32_t* out);
  bool rfx(ByteSpan& cursor, MergeRange* out);
  bool finite_double(ByteSpan& cursor, double* out);
  bool xlwidestring(ByteSpan& cursor, std::string* out);

  /// Stores `error`; always false.
  bool fail(Error error);
  /// The stored error; call once, after a step returned false.
  Error take_error() { return std::move(error_); }

 private:
  Error error_;
};

/// Decodes an MS-XLSB `RkNumber` ([MS-XLSB] §2.5.121).
///
/// The 32-bit value carries:
///   * bit 0       — `fX100`: divide by 100 if set.
///   * bit 1       — `fInt`: the upper 30 bits represent a signed
///                   integer when set, otherwise the upper bits of an
///                   IEEE 754 double (lower 34 bits zeroed).
///   * bits 2..31  — the 30-bit payload (signed when `fInt` is set).
///
/// The function does *not* advance any cursor — callers pass in the
/// raw 32-bit RK value already extracted via `read_u32`.
double decode_rk_number(std::uint32_t rk);

/// One framed record of a buffer, by offset.
struct FramedRecord {
  std::uint16_t type = 0;
  ByteSpan payload{};
  std::size_t begin = 0;
  std::size_t end = 0;
};

/// Splits `buf` into framed records; empty when it does not parse whole.
std::vector<FramedRecord> split_records(const std::vector<std::uint8_t>& buf);

/// Offset of the first framed record of `type` in `buf`, or `buf.size()` when
/// there is none before a framing error.
std::size_t find_record_offset(const std::vector<std::uint8_t>& buf, std::uint16_t type);

/// True when `buf` holds a record of `type` before any framing error.
bool contains_record_type(const std::vector<std::uint8_t>& buf, std::uint16_t type);

/// Appends `rec`'s framed bytes from `src` to `dst`.
void append_record(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& src, const FramedRecord& rec);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_RECORD_H_
