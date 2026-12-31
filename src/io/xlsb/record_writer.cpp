//
// Implementation of the MS-XLSB record-emission primitives. The byte
// layout matches `io/xlsb/record.cpp` exactly so every helper is the
// inverse of its `read_*` counterpart.

#include "io/xlsb/record_writer.h"

#include <cmath>
#include <cstdint>
#include <cstring>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xlsb/frt_records.h"
#include "io/xlsb/record.h"
#include "io/zip_reader.h"
#include "utils/text_ops.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// Appends `value` as an MSB-continuation varint with at most
/// `max_bytes` 7-bit groups. Mirrors `record.cpp::ReadVarInt`. Each
/// emitted byte's MSB is set when more groups follow; the last group
/// is emitted with the MSB clear. Always emits at least one byte (the
/// minimum representation for `value == 0`).
void EmitVarInt(std::vector<std::uint8_t>& dst, std::uint32_t value, std::size_t max_bytes) {
  for (std::size_t i = 0; i < max_bytes; ++i) {
    const std::uint8_t low7 = static_cast<std::uint8_t>(value & 0x7FU);
    value >>= 7;
    if (value == 0U) {
      dst.push_back(low7);
      return;
    }
    dst.push_back(static_cast<std::uint8_t>(low7 | 0x80U));
  }
  // Caller bug: value didn't fit in `max_bytes` 7-bit groups. Defensive
  // fallback: drop the MSB on the last byte we wrote so the stream
  // doesn't claim a continuation that isn't there. The reader will
  // surface a `kIoXlsbRecordTruncated` if the value was actually used.
  if (!dst.empty()) {
    dst.back() &= 0x7FU;
  }
}

/// Returns the 4-byte `RkNumber` encoding of `value` ([MS-XLSB]
/// §2.5.121). The single place the three candidate forms are ranked, so
/// `emit_rk_number` and `rk_round_trips_value` can never disagree about
/// which one a given value takes.
std::uint32_t EncodeRkNumber(double value) {
  constexpr double kMin = -static_cast<double>(1 << 29);
  constexpr double kMax = static_cast<double>((1 << 29) - 1);
  // 1) Integer form: shortest representation when applicable. Negative
  // zero is excluded because the integer payload cannot carry its sign.
  if (value != 0.0 || !std::signbit(value)) {
    if (value == std::trunc(value) && value >= kMin && value <= kMax) {
      const std::int32_t signed_payload = static_cast<std::int32_t>(value);
      // Pack the 30-bit signed integer into the upper 30 bits with
      // the low two bits as flags. The reader decodes by arithmetic-
      // shifting `static_cast<int32_t>(payload) >> 2`, which we mirror
      // here by shifting the signed value left by 2 (UB-free for
      // values in `[-(1<<29), (1<<29)-1]`, which is what we just
      // checked).
      const std::uint32_t shifted = static_cast<std::uint32_t>(signed_payload)
                                    << 2;      // wraps for negatives, decoded via arithmetic shift
      return (shifted & 0xFFFFFFFCU) | 0x02U;  // fInt=1, fX100=0
    }
  }

  // 2) x100 form: integer * 0.01 in the 30-bit range. Note we only
  // reach here when the integer form did not apply (which means
  // `value` is not already an exact integer in the 30-bit range);
  // this avoids preferring the longer `123 * 100` form over the
  // bare integer `123`. Negative zero is also rejected here because
  // the integer-form path already declined it (sign bit is lost).
  // `scaled` may have rounded, so the form is only lossless when
  // dividing back by 100 lands on `value` again — `rk_round_trips_value`
  // is what tells callers whether that held.
  if (value != 0.0 || !std::signbit(value)) {
    const double scaled = value * 100.0;
    if (scaled == std::trunc(scaled) && scaled >= kMin && scaled <= kMax) {
      const std::int32_t signed_payload = static_cast<std::int32_t>(scaled);
      const std::uint32_t shifted = static_cast<std::uint32_t>(signed_payload) << 2;
      return (shifted & 0xFFFFFFFCU) | 0x03U;  // fInt=1, fX100=1
    }
  }

  // 3) IEEE 754 form: store the upper 32 bits with the low two bits
  // cleared. Lossy unless the lower 34 bits of the bit pattern were
  // already zero — callers that need lossless output must use
  // BrtCellReal instead (see `rk_round_trips_value`).
  std::uint64_t bits = 0;
  std::memcpy(&bits, &value, sizeof(value));
  return static_cast<std::uint32_t>(bits >> 32) & 0xFFFFFFFCU;  // fInt=0, fX100=0
}

/// Decodes one UTF-8 codepoint from `text[i..]` and advances `i` past
/// the consumed bytes. A lone surrogate's 3-byte form yields the surrogate,
/// stored as its UTF-16 unit as Excel stores it; any other ill-formed
/// sequence yields `0xFFFD`, consuming exactly one byte.
std::uint32_t DecodeUtf8(std::string_view text, std::size_t& i) {
  const Utf8DecodeResult decoded = decode_first_utf8_codepoint(text.substr(i));
  if (!decoded.valid) {
    std::size_t step = 0;
    const std::uint32_t cp = decode_utf8_step(text, i, &step);
    if (step == 3U && cp >= 0xD800U && cp <= 0xDFFFU) {
      i += step;
      return cp;
    }
    // One U+FFFD per ill-formed byte, then resynchronise at the next byte.
    ++i;
    return 0xFFFDU;
  }
  i += decoded.byte_len;
  return decoded.codepoint;
}

}  // namespace

Error refuse_write(const std::string& what) {
  return make_error(FormulonErrorCode::kInvalidArgument, what, kWriteXlsbContext);
}

Error not_writable(std::string_view kind, std::size_t sheet_index) {
  std::string context(kWriteXlsbContext);
  context.append(" kind=").append(kind).append(" sheet_index=").append(std::to_string(sheet_index));
  return make_error(FormulonErrorCode::kIoFeatureNotWritable,
                    "the workbook holds a feature this writer cannot write to xlsb", std::move(context));
}

void emit_u8(std::vector<std::uint8_t>& dst, std::uint8_t value) {
  dst.push_back(value);
}

void emit_u16(std::vector<std::uint8_t>& dst, std::uint16_t value) {
  dst.push_back(static_cast<std::uint8_t>(value & 0xFFU));
  dst.push_back(static_cast<std::uint8_t>((value >> 8) & 0xFFU));
}

void emit_u32(std::vector<std::uint8_t>& dst, std::uint32_t value) {
  dst.push_back(static_cast<std::uint8_t>(value & 0xFFU));
  dst.push_back(static_cast<std::uint8_t>((value >> 8) & 0xFFU));
  dst.push_back(static_cast<std::uint8_t>((value >> 16) & 0xFFU));
  dst.push_back(static_cast<std::uint8_t>((value >> 24) & 0xFFU));
}

void emit_rfx(std::vector<std::uint8_t>& dst, const MergeRange& rect) {
  emit_u32(dst, rect.first_row);
  emit_u32(dst, rect.last_row);
  emit_u32(dst, rect.first_col);
  emit_u32(dst, rect.last_col);
}

void emit_double(std::vector<std::uint8_t>& dst, double value) {
  std::uint64_t bits = 0;
  std::memcpy(&bits, &value, sizeof(value));
  emit_u32(dst, static_cast<std::uint32_t>(bits & 0xFFFFFFFFU));
  emit_u32(dst, static_cast<std::uint32_t>((bits >> 32) & 0xFFFFFFFFU));
}

void emit_blob(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& blob) {
  emit_u32(dst, static_cast<std::uint32_t>(blob.size()));
  dst.insert(dst.end(), blob.begin(), blob.end());
}

void emit_cell_parsed_formula(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& rgce,
                              const std::vector<std::uint8_t>& rgcb) {
  emit_blob(dst, rgce);
  emit_blob(dst, rgcb);
}

std::size_t emit_utf16_units(std::vector<std::uint8_t>& dst, std::string_view text) {
  std::size_t units = 0;
  std::size_t i = 0;
  while (i < text.size()) {
    const std::uint32_t cp = DecodeUtf8(text, i);
    if (cp < 0x10000U) {
      emit_u16(dst, static_cast<std::uint16_t>(cp));
      ++units;
    } else {
      // Surrogate pair.
      const std::uint32_t adjusted = cp - 0x10000U;
      emit_u16(dst, static_cast<std::uint16_t>(0xD800U + (adjusted >> 10)));
      emit_u16(dst, static_cast<std::uint16_t>(0xDC00U + (adjusted & 0x3FFU)));
      units += 2U;
    }
  }
  return units;
}

void emit_xlwidestring(std::vector<std::uint8_t>& dst, std::string_view text) {
  // The code-unit count is patched into the prefix once the body is written.
  const std::size_t prefix_at = dst.size();
  emit_u32(dst, 0U);
  const std::size_t units = emit_utf16_units(dst, text);
  store_u32(dst.data() + prefix_at, static_cast<std::uint32_t>(units));
}

void emit_xlnullablewidestring(std::vector<std::uint8_t>& dst, std::optional<std::string_view> text) {
  if (!text.has_value()) {
    emit_u32(dst, 0xFFFFFFFFU);
    return;
  }
  emit_xlwidestring(dst, text.value());
}

void emit_rk_number(std::vector<std::uint8_t>& dst, double value) {
  emit_u32(dst, EncodeRkNumber(value));
}

bool rk_round_trips_value(double value) {
  // Non-finite values have no `RkNumber` spelling: the IEEE form would
  // carry the exponent through, but a NaN payload is not a value the
  // cell writer should be routing into a 4-byte encoding at all.
  if (std::isnan(value) || std::isinf(value)) {
    return false;
  }
  // Negative zero survives the IEEE form bit-for-bit, but the writer
  // still prefers `BrtCellReal` for it so the sign never depends on
  // which of the three encodings was picked.
  if (value == 0.0 && std::signbit(value)) {
    return false;
  }
  // Everything else is answered by the encoder itself: whether the
  // chosen form reproduces `value` is a property of `EncodeRkNumber`'s
  // output, not of a predicate that re-derives the form selection. A
  // value like `3611469.5700000003` passes the `value * 100.0`
  // integrality test only because the multiplication rounds, and the
  // decode then yields a different double; comparing bit patterns is
  // the only test that rejects it.
  const double decoded = decode_rk_number(EncodeRkNumber(value));
  std::uint64_t value_bits = 0;
  std::uint64_t decoded_bits = 0;
  std::memcpy(&value_bits, &value, sizeof(value));
  std::memcpy(&decoded_bits, &decoded, sizeof(decoded));
  return value_bits == decoded_bits;
}

void emit_record(std::vector<std::uint8_t>& dst, std::uint16_t type, ByteSpan payload) {
  EmitVarInt(dst, static_cast<std::uint32_t>(type), /*max_bytes=*/2);
  EmitVarInt(dst, static_cast<std::uint32_t>(payload.size), /*max_bytes=*/4);
  if (payload.size > 0 && payload.data != nullptr) {
    dst.insert(dst.end(), payload.data, payload.data + payload.size);
  }
}

void emit_record(std::vector<std::uint8_t>& dst, std::uint16_t type, const std::vector<std::uint8_t>& payload) {
  emit_record(dst, type, ByteSpan{payload.data(), payload.size()});
}

void emit_empty_record(std::vector<std::uint8_t>& dst, std::uint16_t type) {
  emit_record(dst, type, ByteSpan{});
}

void emit_count_record(std::vector<std::uint8_t>& dst, std::uint16_t type, std::size_t count) {
  std::vector<std::uint8_t> payload;
  emit_u32(payload, static_cast<std::uint32_t>(count));
  emit_record(dst, type, payload);
}

void emit_raw_records(std::vector<std::uint8_t>& dst, const std::vector<pivot_records::RawRecord>& recs) {
  for (const pivot_records::RawRecord& rec : recs) {
    emit_record(dst, rec.type, rec.payload);
  }
}

void emit_acuid(std::vector<std::uint8_t>& dst, const std::array<std::uint8_t, 6>& begin_payload,
                const std::array<std::uint8_t, 16>& guid) {
  emit_record(dst, kAcBegin, ByteSpan{begin_payload.data(), begin_payload.size()});
  emit_record(dst, kUid, ByteSpan{guid.data(), guid.size()});
  emit_record(dst, kAcEnd, ByteSpan{});
}

void emit_frt_begin(std::vector<std::uint8_t>& dst, std::uint32_t version) {
  std::vector<std::uint8_t> payload;
  emit_u32(payload, version);
  emit_record(dst, kFrtBegin, payload);
}

void insert_block(std::vector<std::uint8_t>& buf, const std::vector<std::uint8_t>& block,
                  bool (*precedes)(std::uint16_t)) {
  if (block.empty()) {
    return;
  }
  const std::vector<FramedRecord> recs = split_records(buf);
  if (!buf.empty() && recs.empty()) {
    return;
  }
  std::size_t insert_at = 0;
  for (const FramedRecord& rec : recs) {
    if (precedes(rec.type)) {
      insert_at = rec.end;
    }
  }
  buf.insert(buf.begin() + static_cast<std::ptrdiff_t>(insert_at), block.begin(), block.end());
}

void insert_framed_block(std::vector<std::uint8_t>& buf, const std::vector<std::uint8_t>& block,
                         bool (*precedes)(std::uint16_t), std::uint16_t begin_type, std::uint16_t end_type) {
  if (block.empty()) {
    return;
  }
  std::vector<std::uint8_t> framed;
  emit_record(framed, begin_type, ByteSpan{});
  framed.insert(framed.end(), block.begin(), block.end());
  emit_record(framed, end_type, ByteSpan{});
  insert_block(buf, framed, precedes);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
