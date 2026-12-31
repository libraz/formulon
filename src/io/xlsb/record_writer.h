//
// MS-XLSB record-emission primitives — symmetric inverse of
// `io/xlsb/record.{h,cpp}`. Every helper here writes the exact byte
// sequence that the matching reader helper consumes, so a record
// emitted by `emit_record` round-trips through `read_record` to the
// same `(type, payload)` pair.
//
// `io/xlsb/writer.cpp` composes these primitives to build:
//
//   * variable-length record headers (1- or 2-byte type, 1..4-byte
//     payload size with MSB-set continuation, per [MS-XLSB] §2.1.4);
//   * little-endian fixed-width unsigned integers;
//   * `XLWideString` (length-prefixed UTF-16LE);
//   * `XLNullableWideString` (XLWideString + the `0xFFFFFFFF` sentinel
//     for null);
//   * `RkNumber` (integer or scaled IEEE 754 double, [MS-XLSB] §2.5.121).
//
// Design references:
//   * [MS-XLSB] §2.1 (Record framing) and §2.5.121 (RkNumber)

#ifndef FORMULON_IO_XLSB_RECORD_WRITER_H_
#define FORMULON_IO_XLSB_RECORD_WRITER_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "io/xlsb/pivot_records_common.h"
#include "io/zip_reader.h"
#include "merge_range.h"
#include "utils/error.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Error context string shared by every XLSB writer failure.
inline constexpr const char* kWriteXlsbContext = "context=write_xlsb";

/// Builds a `kInvalidArgument` error with the XLSB writer context.
Error refuse_write(const std::string& what);

/// Builds the `kIoFeatureNotWritable` error of a save that meets a feature
/// the XLSB records cannot hold; the context names it as `kind=<kind>` and
/// the sheet as `sheet_index=<sheet_index>`.
Error not_writable(std::string_view kind, std::size_t sheet_index);

/// Appends a single 8-bit unsigned integer to `dst`.
void emit_u8(std::vector<std::uint8_t>& dst, std::uint8_t value);

/// Appends a little-endian 16-bit unsigned integer to `dst`.
void emit_u16(std::vector<std::uint8_t>& dst, std::uint16_t value);

/// Appends a little-endian 32-bit unsigned integer to `dst`.
void emit_u32(std::vector<std::uint8_t>& dst, std::uint32_t value);

/// Appends an `RfX` rectangle (rwFirst, rwLast, colFirst, colLast as u32) to `dst`.
void emit_rfx(std::vector<std::uint8_t>& dst, const MergeRange& rect);

/// Appends a little-endian IEEE 754 64-bit double to `dst`.
void emit_double(std::vector<std::uint8_t>& dst, double value);

/// Appends `blob` as a u32 byte count followed by the bytes.
void emit_blob(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& blob);

/// Appends a `CellParsedFormula`: `cce` + `rgce` + `cb` + `rgcb`.
void emit_cell_parsed_formula(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& rgce,
                              const std::vector<std::uint8_t>& rgcb);

/// Appends the UTF-16LE code units of the UTF-8 `text` to `dst` (surrogate
/// pairs above the BMP, a lone surrogate's 3-byte form as its unit, U+FFFD
/// per other ill-formed byte) and returns the number of code units written.
std::size_t emit_utf16_units(std::vector<std::uint8_t>& dst, std::string_view text);

/// Appends an `XLWideString` ([MS-XLSB] §2.5.166) to `dst`:
///   * `u32` count of UTF-16 code units (cch);
///   * `cch` UTF-16LE code units of the input UTF-8 `text`.
///
/// Surrogate pairs are emitted for code points outside the BMP. The
/// input must be valid UTF-8 apart from lone surrogates, which are
/// stored as their unit; other ill-formed sequences are surfaced as
/// U+FFFD, matching what we do for malformed bytes elsewhere in the
/// engine. Empty input emits a 4-byte length prefix of zero followed
/// by no UTF-16 code units.
void emit_xlwidestring(std::vector<std::uint8_t>& dst, std::string_view text);

/// Appends an `XLNullableWideString` ([MS-XLSB] §2.5.167) to `dst`.
///   * `std::nullopt`         -> 4-byte sentinel `0xFFFFFFFF`.
///   * present empty string  -> length-zero XLWideString (4 bytes).
///   * present non-empty     -> regular XLWideString.
void emit_xlnullablewidestring(std::vector<std::uint8_t>& dst, std::optional<std::string_view> text);

/// Encodes `value` as an MS-XLSB `RkNumber` ([MS-XLSB] §2.5.121) and
/// appends the 4-byte little-endian encoding to `dst`.
///
/// Encoding choices:
///   * Integer form (`fInt=1`) when `value` is an exact integer in the
///     30-bit signed range `[-(1<<29), (1<<29) - 1]` and not negative
///     zero. The 30-bit two's-complement payload is shifted into the
///     upper 30 bits.
///   * Scaled-x100 form (`fX100=1`) when `value * 100` is an exact
///     integer in the 30-bit signed range AND has more precision than
///     the bare integer encoding could carry (used for currency-style
///     values like `123.45`). We only opt into x100 when `value` is
///     not already an exact integer — otherwise the bare integer form
///     is shorter and cleaner. The form is not lossless for every
///     value it accepts: `value * 100.0` can round to an integer that
///     divides back to a different double.
///   * IEEE 754 form otherwise: the upper 32 bits of the double's bit
///     pattern are masked with the low two bits cleared. This is
///     lossy unless the lower 34 bits of the double's bit pattern are
///     zero, so callers that need to preserve full precision (e.g.
///     `1.0/3.0`) must use `BrtCellReal` instead. The writer's cell
///     dispatcher (`cell_writer.{h,cpp}`) makes that choice.
///
/// The companion predicate `rk_round_trips_value` reports whether
/// `decode_rk_number(emit_rk_number(...))` will reproduce `value`
/// exactly. Callers that demand exact round-trip should consult it
/// before choosing between `BrtCellRk` and `BrtCellReal`.
void emit_rk_number(std::vector<std::uint8_t>& dst, double value);

/// Returns `true` when `emit_rk_number(value)` decodes back to the
/// identical IEEE 754 bit pattern. The answer is obtained by decoding
/// the encoding this writer would actually emit, so no form can be
/// accepted on a proxy test that the encoding then fails to honour.
///
/// Non-finite values and negative zero always answer `false`: they have
/// no `RkNumber` spelling the cell writer should reach for, so they are
/// routed to `BrtCellReal` regardless of what the bit comparison would
/// say.
bool rk_round_trips_value(double value);

/// Appends one framed record to `dst`:
///   * variable-length record-type (1 or 2 MSB-continuation bytes);
///   * variable-length payload size (1..4 MSB-continuation bytes);
///   * `payload` bytes verbatim.
///
/// Round-tripping: bytes produced by this helper are accepted by
/// `read_record` and yield the same `(type, payload)` tuple. The
/// type and size encodings are minimal-length (we emit only as many
/// continuation bytes as required to represent the value).
void emit_record(std::vector<std::uint8_t>& dst, std::uint16_t type, ByteSpan payload);

/// Convenience overload: same as the `ByteSpan` form, but takes the
/// payload as a `std::vector` (which is what the cell/sheet writers
/// build their bodies into). Avoids forcing every caller to construct
/// a `ByteSpan` at the call site.
void emit_record(std::vector<std::uint8_t>& dst, std::uint16_t type, const std::vector<std::uint8_t>& payload);

/// Appends a record of `type` with an empty payload.
void emit_empty_record(std::vector<std::uint8_t>& dst, std::uint16_t type);

/// Appends a record of `type` whose payload is the u32 `count`.
void emit_count_record(std::vector<std::uint8_t>& dst, std::uint16_t type, std::size_t count);

/// Appends each of `recs` as one record, unchanged.
void emit_raw_records(std::vector<std::uint8_t>& dst, const std::vector<pivot_records::RawRecord>& recs);

/// Appends BrtACBegin (`begin_payload`), BrtUid (`guid`) and BrtACEnd.
void emit_acuid(std::vector<std::uint8_t>& dst, const std::array<std::uint8_t, 6>& begin_payload,
                const std::array<std::uint8_t, 16>& guid);

/// Appends BrtFRTBegin carrying the u32 `version`.
void emit_frt_begin(std::vector<std::uint8_t>& dst, std::uint32_t version);

/// Inserts the records of `block` into the record stream `buf`, directly after the last record whose type `precedes`
/// accepts (at the front when none does). An empty `block`, or a non-empty `buf` that does not split into records,
/// leaves `buf` unchanged.
void insert_block(std::vector<std::uint8_t>& buf, const std::vector<std::uint8_t>& block,
                  bool (*precedes)(std::uint16_t));

/// `insert_block` with a non-empty `block` wrapped in `begin_type` / `end_type` records.
void insert_framed_block(std::vector<std::uint8_t>& buf, const std::vector<std::uint8_t>& block,
                         bool (*precedes)(std::uint16_t), std::uint16_t begin_type, std::uint16_t end_type);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_RECORD_WRITER_H_
