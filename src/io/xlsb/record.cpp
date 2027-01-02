//
// Implementation of the MS-XLSB record framing primitives. See
// `io/xlsb/record.h` for the wire-format reference.

#include "io/xlsb/record.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string>
#include <utility>
#include <vector>

#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// Reads up to `max_bytes` MSB-continuation bytes into `out`, where each
/// byte contributes 7 bits in little-endian order, and returns the value.
/// Fails on truncation or when every byte carries the continuation bit.
/// Used for both the record-type and payload-size variable-length integers.
Expected<std::uint32_t, Error> ReadVarInt(ByteSpan& cursor, std::size_t max_bytes, const char* what) {
  std::uint32_t value = 0;
  for (std::size_t i = 0; i < max_bytes; ++i) {
    if (cursor.size == 0) {
      std::string ctx("context=xlsb.record what=");
      ctx.append(what);
      ctx.append(" byte_index=");
      ctx.append(std::to_string(i));
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb varint truncated", std::move(ctx));
    }
    const std::uint8_t b = cursor.data[0];
    cursor.data += 1;
    cursor.size -= 1;
    value |= static_cast<std::uint32_t>(b & 0x7F) << (7 * i);
    if ((b & 0x80) == 0) {
      return value;
    }
  }
  // All `max_bytes` had the continuation bit set, which is malformed.
  std::string ctx("context=xlsb.record what=");
  ctx.append(what);
  return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb varint exceeded max length", std::move(ctx));
}

}  // namespace

Error read_out_of_range(std::size_t width) {
  const char* message = width == 1U   ? "xlsb u8 read out of range"
                        : width == 2U ? "xlsb u16 read out of range"
                        : width == 4U ? "xlsb u32 read out of range"
                                      : "xlsb double read out of range";
  return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, message, "context=xlsb.record");
}

Expected<std::uint8_t, Error> read_u8(ByteSpan& cursor) {
  if (cursor.size < 1) {
    return read_out_of_range(1U);
  }
  const std::uint8_t v = cursor.data[0];
  cursor.data += 1;
  cursor.size -= 1;
  return v;
}

Expected<std::uint16_t, Error> read_u16(ByteSpan& cursor) {
  if (cursor.size < 2) {
    return read_out_of_range(2U);
  }
  const std::uint16_t v = load_u16(cursor.data);
  cursor.data += 2;
  cursor.size -= 2;
  return v;
}

Expected<std::uint32_t, Error> read_u32(ByteSpan& cursor) {
  if (cursor.size < 4) {
    return read_out_of_range(4U);
  }
  const std::uint32_t v = load_u32(cursor.data);
  cursor.data += 4;
  cursor.size -= 4;
  return v;
}

Expected<MergeRange, Error> read_rfx(ByteSpan& cursor) {
  if (cursor.size < 16U) {
    return read_out_of_range(4U);
  }
  MergeRange r;
  r.first_row = load_u32(cursor.data);
  r.last_row = load_u32(cursor.data + 4);
  r.first_col = load_u32(cursor.data + 8);
  r.last_col = load_u32(cursor.data + 12);
  cursor.data += 16;
  cursor.size -= 16;
  return r;
}

Expected<double, Error> read_double(ByteSpan& cursor) {
  if (cursor.size < sizeof(double)) {
    return read_out_of_range(sizeof(double));
  }
  double value = 0.0;
  std::memcpy(&value, cursor.data, sizeof(value));
  cursor.data += sizeof(double);
  cursor.size -= sizeof(double);
  return value;
}

Expected<double, Error> require_finite(double value) {
  if (!std::isfinite(value)) {
    return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, "xlsb number is not finite", "context=xlsb.record");
  }
  return value;
}

Expected<double, Error> read_finite_double(ByteSpan& cursor) {
  ASSIGN_OR_RETURN(const double value, read_double(cursor));
  return require_finite(value);
}

void append_utf16le_as_utf8(const std::uint8_t* data, std::uint32_t units, std::string* out) {
  // Every unit takes at most 3 UTF-8 bytes; a surrogate pair takes 4 over two units.
  out->reserve(out->size() + static_cast<std::size_t>(units) * 3U);
  for (std::uint32_t i = 0; i < units; ++i) {
    const std::size_t offset = static_cast<std::size_t>(i) * 2U;
    const std::uint32_t cu = load_u16(data + offset);
    std::uint32_t cp = cu;
    // Surrogate pair: high surrogate followed by low surrogate; a lone unit passes through.
    if (cu >= 0xD800U && cu <= 0xDBFFU && i + 1U < units) {
      const std::size_t low_offset = offset + 2U;
      const std::uint32_t low = load_u16(data + low_offset);
      if (low >= 0xDC00U && low <= 0xDFFFU) {
        cp = 0x10000U + ((cu - 0xD800U) << 10) + (low - 0xDC00U);
        ++i;
      }
    }
    if (cp < 0x80U) {
      out->push_back(static_cast<char>(cp));
    } else if (cp < 0x800U) {
      out->push_back(static_cast<char>(0xC0U | (cp >> 6)));
      out->push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
    } else if (cp < 0x10000U) {
      out->push_back(static_cast<char>(0xE0U | (cp >> 12)));
      out->push_back(static_cast<char>(0x80U | ((cp >> 6) & 0x3FU)));
      out->push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
    } else {
      out->push_back(static_cast<char>(0xF0U | (cp >> 18)));
      out->push_back(static_cast<char>(0x80U | ((cp >> 12) & 0x3FU)));
      out->push_back(static_cast<char>(0x80U | ((cp >> 6) & 0x3FU)));
      out->push_back(static_cast<char>(0x80U | (cp & 0x3FU)));
    }
  }
}

bool read_utf16_units(ByteSpan& cursor, std::uint32_t units, std::string* out) {
  // Compare in the destination width before multiplying: on wasm32 a hostile
  // u32 `units` can wrap `units * 2` back below `cursor.size`.
  if (units > cursor.size / 2U) {
    return false;
  }
  const std::size_t byte_len = static_cast<std::size_t>(units) * 2U;
  append_utf16le_as_utf8(cursor.data, units, out);
  cursor.data += byte_len;
  cursor.size -= byte_len;
  return true;
}

Expected<std::string, Error> read_xlwidestring(ByteSpan& cursor) {
  ASSIGN_OR_RETURN(auto len, read_u32(cursor));
  std::string out;
  if (!read_utf16_units(cursor, len, &out)) {
    std::string ctx("context=xlsb.record what=XLWideString cch=");
    ctx.append(std::to_string(len));
    ctx.append(" cursor_size=");
    ctx.append(std::to_string(cursor.size));
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb wide-string body truncated", std::move(ctx));
  }
  return out;
}

Expected<std::string, Error> read_short_widestring(ByteSpan& cursor) {
  ASSIGN_OR_RETURN(const std::uint16_t len, read_u16(cursor));
  std::string out;
  if (!read_utf16_units(cursor, len, &out)) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtDXF string truncated",
                      "context=xlsb.record what=ShortWideString");
  }
  return out;
}

Expected<std::string, Error> read_xlnullablewidestring(ByteSpan& cursor) {
  if (cursor.size < 4) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb nullable-wide-string len truncated",
                      "context=xlsb.record");
  }
  // Peek at the length prefix without consuming, so the null sentinel
  // (`0xFFFFFFFF`) advances exactly four bytes and produces an empty
  // string without invoking the wide-string body decoder.
  const std::uint32_t len = load_u32(cursor.data);
  if (len == 0xFFFFFFFFU) {
    cursor.data += 4;
    cursor.size -= 4;
    return std::string{};
  }
  return read_xlwidestring(cursor);
}

namespace {

template <typename T>
bool store_field(Expected<T, Error> value, T* out, FieldReader* reader) {
  if (!value) {
    return reader->fail(std::move(value.error()));
  }
  *out = std::move(value.value());
  return true;
}

}  // namespace

bool FieldReader::u8(ByteSpan& cursor, std::uint8_t* out) {
  return store_field(read_u8(cursor), out, this);
}

bool FieldReader::u16(ByteSpan& cursor, std::uint16_t* out) {
  return store_field(read_u16(cursor), out, this);
}

bool FieldReader::u32(ByteSpan& cursor, std::uint32_t* out) {
  return store_field(read_u32(cursor), out, this);
}

bool FieldReader::rfx(ByteSpan& cursor, MergeRange* out) {
  return store_field(read_rfx(cursor), out, this);
}

bool FieldReader::finite_double(ByteSpan& cursor, double* out) {
  return store_field(read_finite_double(cursor), out, this);
}

bool FieldReader::xlwidestring(ByteSpan& cursor, std::string* out) {
  return store_field(read_xlwidestring(cursor), out, this);
}

bool FieldReader::fail(Error error) {
  error_ = std::move(error);
  return false;
}

double decode_rk_number(std::uint32_t rk) {
  // Bit 0: fX100 — divide result by 100.
  // Bit 1: fInt  — upper 30 bits are a signed integer (vs. truncated
  //                IEEE-754 double).
  const bool f_x100 = (rk & 0x1U) != 0;
  const bool f_int = (rk & 0x2U) != 0;
  const std::uint32_t payload = rk & 0xFFFFFFFCU;  // upper 30 bits in place
  double out = 0.0;
  if (f_int) {
    // Sign-extend the 30-bit signed integer payload.
    const std::int32_t signed_payload = static_cast<std::int32_t>(payload) >> 2;  // arithmetic shift
    out = static_cast<double>(signed_payload);
  } else {
    // Reconstruct the IEEE 754 double: the 30 bits go into the high 30
    // of the 64-bit double; the low 34 bits are zero.
    const std::uint64_t bits = static_cast<std::uint64_t>(payload) << 32;
    double d;
    std::memcpy(&d, &bits, sizeof(d));
    out = d;
  }
  if (f_x100) {
    out /= 100.0;
  }
  return out;
}

Expected<XlsbRecord, Error> read_record(ByteSpan& cursor) {
  // Record-type: up to 2 MSB-continuation bytes encoding 14 bits.
  ASSIGN_OR_RETURN(auto type, ReadVarInt(cursor, /*max_bytes=*/2, "record_type"));
  // Payload-size: up to 4 MSB-continuation bytes encoding 28 bits.
  ASSIGN_OR_RETURN(auto size, ReadVarInt(cursor, /*max_bytes=*/4, "record_size"));
  const std::uint32_t payload_size = size;
  if (cursor.size < payload_size) {
    std::string ctx("context=xlsb.record need=");
    ctx.append(std::to_string(payload_size));
    ctx.append(" have=");
    ctx.append(std::to_string(cursor.size));
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb record payload truncated", std::move(ctx));
  }
  XlsbRecord rec;
  rec.type = static_cast<std::uint16_t>(type);
  rec.payload = ByteSpan{cursor.data, payload_size};
  cursor.data += payload_size;
  cursor.size -= payload_size;
  return rec;
}

std::vector<FramedRecord> split_records(const std::vector<std::uint8_t>& buf) {
  std::vector<FramedRecord> out;
  ByteSpan cursor{buf.data(), buf.size()};
  while (cursor.size != 0U) {
    const std::size_t begin = static_cast<std::size_t>(cursor.data - buf.data());
    auto rec = read_record(cursor);
    if (!rec) {
      return {};
    }
    out.push_back(
        FramedRecord{rec.value().type, rec.value().payload, begin, static_cast<std::size_t>(cursor.data - buf.data())});
  }
  return out;
}

std::size_t find_record_offset(const std::vector<std::uint8_t>& buf, std::uint16_t type) {
  ByteSpan cursor{buf.data(), buf.size()};
  while (cursor.size != 0U) {
    const std::uint8_t* at = cursor.data;
    auto rec = read_record(cursor);
    if (!rec) {
      break;
    }
    if (rec.value().type == type) {
      return static_cast<std::size_t>(at - buf.data());
    }
  }
  return buf.size();
}

bool contains_record_type(const std::vector<std::uint8_t>& buf, std::uint16_t type) {
  return find_record_offset(buf, type) != buf.size();
}

void append_record(std::vector<std::uint8_t>& dst, const std::vector<std::uint8_t>& src, const FramedRecord& rec) {
  dst.insert(dst.end(), src.begin() + static_cast<std::ptrdiff_t>(rec.begin),
             src.begin() + static_cast<std::ptrdiff_t>(rec.end));
}

bool is_acuid_begin(ByteSpan payload) {
  return payload.size == kAcUidBeginPayload.size() &&
         std::equal(kAcUidBeginPayload.begin(), kAcUidBeginPayload.end(), payload.data);
}

bool is_acuid_wrapper(const XlsbRecord& begin, const XlsbRecord& uid, const XlsbRecord& end) {
  return begin.type == kAcBegin && is_acuid_begin(begin.payload) && uid.type == kUid &&
         uid.payload.size == kGuidBytes && end.type == kAcEnd && end.payload.size == 0U;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
