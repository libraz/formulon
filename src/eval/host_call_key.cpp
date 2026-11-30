// Byte encoding of an asynchronous host call's identity.

#include "eval/host_call_key.h"

#include <cassert>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string_view>

#include "eval/host_call.h"
#include "utils/fnv1a.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace detail {
namespace {

void encode_value(const Value& value, KeyWriter& out) {
  out.byte(static_cast<std::uint8_t>(value.kind()));
  switch (value.kind()) {
    case ValueKind::Blank:
      break;
    case ValueKind::Number: {
      double number = value.as_number();
      if (number == 0.0) {
        number = 0.0;
      }
      std::uint64_t bits = 0;
      static_assert(sizeof(bits) == sizeof(number));
      std::memcpy(&bits, &number, sizeof(bits));
      out.u64(bits);
      break;
    }
    case ValueKind::Bool:
      out.byte(value.as_boolean() ? 1U : 0U);
      break;
    case ValueKind::Text:
      out.string(value.as_text());
      break;
    case ValueKind::Error:
      out.u16(static_cast<std::uint16_t>(value.as_error()));
      break;
    case ValueKind::Picture:
      out.u32(value.as_picture().picture_id);
      break;
    case ValueKind::Array: {
      const ArrayValue* array = value.as_array();
      out.u32(array->rows);
      out.u32(array->cols);
      const std::size_t count = static_cast<std::size_t>(array->rows) * array->cols;
      for (std::size_t i = 0; i < count; ++i) {
        encode_value(array->cells[i], out);
      }
      break;
    }
    case ValueKind::Ref: {
      const RefView ref = value.as_ref();
      out.byte(static_cast<std::uint8_t>(ref.form));
      out.u16(ref.book);
      out.u32(ref.area_count);
      out.u32(ref.rows);
      out.u32(ref.cols);
      for (std::uint32_t i = 0; i < ref.area_count; ++i) {
        const RefArea& area = ref.areas[i];
        out.u32(area.row_first);
        out.u32(area.row_last);
        out.u32(area.col_first);
        out.u32(area.col_last);
        out.u16(area.sheet_first);
        out.u16(area.sheet_last);
      }
      if (ref.element_values != nullptr) {
        const std::size_t count = static_cast<std::size_t>(ref.rows) * ref.cols;
        for (std::size_t i = 0; i < count; ++i) {
          encode_value(ref.element_values[i], out);
        }
      }
      break;
    }
    case ValueKind::Lambda:
      // A LAMBDA is rejected before reaching a host callback.
      break;
  }
}

void encode_area(const HostArea& area, KeyWriter& out) {
  out.u32(area.sheet_index);
  out.string(area.sheet_name);
  out.u32(area.row_first);
  out.u32(area.col_first);
  out.u32(area.row_last);
  out.u32(area.col_last);
  out.u32(area.value_rows);
  out.u32(area.value_cols);
  const std::uint64_t count = static_cast<std::uint64_t>(area.value_rows) * area.value_cols;
  assert(count == 0U || area.values != nullptr);
  for (std::uint64_t i = 0; i < count; ++i) {
    encode_value(area.values[i], out);
  }
}

}  // namespace

void encode_key(std::uint64_t entry_id, bool date1904, const HostArg* args, std::uint32_t arg_count, KeyWriter& out) {
  out.u64(entry_id);
  out.byte(date1904 ? 1U : 0U);
  out.u32(arg_count);
  for (std::uint32_t i = 0; i < arg_count; ++i) {
    const HostArg& arg = args[i];
    out.byte(static_cast<std::uint8_t>(arg.kind));
    switch (arg.kind) {
      case HostArgKind::kValue:
      case HostArgKind::kArray: {
        out.u32(arg.rows);
        out.u32(arg.cols);
        const std::uint64_t count = static_cast<std::uint64_t>(arg.rows) * arg.cols;
        assert(count == 0U || arg.values != nullptr);
        for (std::uint64_t cell = 0; cell < count; ++cell) {
          encode_value(arg.values[cell], out);
        }
        break;
      }
      case HostArgKind::kReference:
        out.u32(arg.area_count);
        assert(arg.area_count == 0U || arg.areas != nullptr);
        for (std::uint32_t area = 0; area < arg.area_count; ++area) {
          encode_area(arg.areas[area], out);
        }
        break;
      case HostArgKind::kOmitted:
        break;
    }
  }
}

std::size_t hash_key(std::string_view key) noexcept {
  return static_cast<std::size_t>(fnv1a64(key));
}

}  // namespace detail
}  // namespace eval
}  // namespace formulon
