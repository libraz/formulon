// Owned copies of values and failure text posted to a host token.
//
// A post is validated and deep-copied before it reaches the store, so the host's buffers can be
// released on return; a read interns the copy into the evaluating arena. Not part of the public API.

#ifndef FORMULON_EVAL_HOST_VALUE_OWNERSHIP_H_
#define FORMULON_EVAL_HOST_VALUE_OWNERSHIP_H_

#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <limits>
#include <memory>
#include <new>
#include <string_view>

#include "eval/array_alloc.h"
#include "eval/host_call.h"
#include "eval/host_token_error.h"
#include "picture_table.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace detail {

inline Error allocation_error() {
  return token_error(FormulonErrorCode::kSecurityResourceLimit, "host call payload exceeds the resource limit");
}

class OwnedText {
 public:
  OwnedText() = default;
  OwnedText(const OwnedText&) = delete;
  OwnedText& operator=(const OwnedText&) = delete;
  OwnedText(OwnedText&&) noexcept = default;
  OwnedText& operator=(OwnedText&&) noexcept = default;

  static Expected<OwnedText, Error> copy(std::string_view text) {
    OwnedText out;
    if (!text.empty()) {
      out.bytes_.reset(new (std::nothrow) char[text.size()]);
      if (!out.bytes_) {
        return allocation_error();
      }
      std::memcpy(out.bytes_.get(), text.data(), text.size());
      out.size_ = text.size();
    }
    return out;
  }

  std::string_view view() const noexcept {
    return size_ == 0U ? std::string_view{} : std::string_view(bytes_.get(), size_);
  }

 private:
  std::unique_ptr<char[]> bytes_;
  std::size_t size_ = 0;
};

inline Expected<void, Error> check_post_element(const Value& value) {
  if (value.is_text()) {
    if (!sheet_names::valid_utf8(value.as_text())) {
      return token_error(FormulonErrorCode::kBindingUtf8EncodingError, "host result text is not valid UTF-8");
    }
  }
  return check_host_result_element(value);
}

struct ValueArrayDeleter {
  void operator()(Value* values) const noexcept { std::free(values); }
};

class OwnedValue {
 public:
  OwnedValue() = default;
  OwnedValue(const OwnedValue&) = delete;
  OwnedValue& operator=(const OwnedValue&) = delete;
  OwnedValue(OwnedValue&&) noexcept = default;
  OwnedValue& operator=(OwnedValue&&) noexcept = default;

  static OwnedValue scalar(Value value) noexcept {
    OwnedValue out;
    out.scalar_ = value;
    return out;
  }

  static Expected<OwnedValue, Error> from_scalar(const Value& value) {
    return from_values(1U, 1U, /*is_array=*/false, &value, 1U, /*array_blanks_are_zero=*/false);
  }

  static Expected<OwnedValue, Error> from_value(const Value& value) {
    if (!value.is_array()) {
      return from_scalar(value);
    }
    const ArrayValue* array = value.as_array();
    const std::uint64_t count = static_cast<std::uint64_t>(array->rows) * array->cols;
    if (count > std::numeric_limits<std::size_t>::max()) {
      return allocation_error();
    }
    return from_values(array->rows, array->cols, /*is_array=*/true, array->cells, static_cast<std::size_t>(count),
                       /*array_blanks_are_zero=*/false);
  }

  static Expected<OwnedValue, Error> from_array(std::uint32_t rows, std::uint32_t columns, const Value* values) {
    if (auto shape = check_host_result_shape(rows, columns); !shape) {
      return shape.error();
    }
    const std::uint64_t wide_count = static_cast<std::uint64_t>(rows) * columns;
    return from_values(rows, columns, /*is_array=*/true, values, static_cast<std::size_t>(wide_count),
                       /*array_blanks_are_zero=*/true);
  }

  std::size_t size() const noexcept { return is_array_ ? static_cast<std::size_t>(rows_) * columns_ : 1U; }

  Value materialize(Arena& arena) const noexcept {
    if (!is_array_) {
      return copy_to_arena(scalar_, arena);
    }
    Value* cells = nullptr;
    ArrayValue* array = allocate_array_value(rows_, columns_, arena, cells, kMaxHostResultElements);
    if (array == nullptr) {
      return Value::error(ErrorCode::Num);
    }
    const std::size_t count = static_cast<std::size_t>(rows_) * columns_;
    for (std::size_t i = 0; i < count; ++i) {
      cells[i] = copy_to_arena(cells_[i], arena);
      if (cells[i].is_error() && cells[i].as_error() == ErrorCode::Num && cells_[i].is_text()) {
        return Value::error(ErrorCode::Num);
      }
    }
    return Value::array(array);
  }

  void normalize_pictures(const PictureTable& pictures) noexcept {
    Value* values = is_array_ ? cells_.get() : &scalar_;
    const std::size_t count = size();
    for (std::size_t i = 0; i < count; ++i) {
      if (values[i].is_picture()) {
        const PicturePayload picture = values[i].as_picture();
        const PictureEntry* entry = pictures.entry(picture.picture_id);
        values[i] = entry == nullptr ? Value::error(ErrorCode::Value)
                                     : Value::picture(PicturePayload{picture.picture_id, entry->media_id},
                                                      values[i].picture_origin());
      }
    }
  }

 private:
  static Value copy_to_arena(const Value& value, Arena& arena) noexcept {
    if (value.is_text()) {
      const std::string_view text = value.as_text();
      if (text.empty()) {
        return Value::text({});
      }
      const std::string_view interned = arena.intern(text);
      if (interned.empty()) {
        return Value::error(ErrorCode::Num);
      }
      return Value::text(interned);
    }
    return value;
  }

  static Expected<OwnedValue, Error> from_values(std::uint32_t rows, std::uint32_t columns, bool is_array,
                                                 const Value* values, std::size_t count, bool array_blanks_are_zero) {
    if (is_array && (rows == 0U || columns == 0U)) {
      return scalar(Value::error(ErrorCode::Calc));
    }
    if (count > kMaxHostResultElements) {
      return token_error(FormulonErrorCode::kSecurityResourceLimit, "result array has more than 2^24 elements");
    }
    if (count != 0U && values == nullptr) {
      return token_error(FormulonErrorCode::kBindingNullPointer, "values is null");
    }

    std::size_t text_bytes = 0;
    for (std::size_t i = 0; i < count; ++i) {
      if (auto checked = check_post_element(values[i]); !checked) {
        return checked.error();
      }
      if (values[i].is_text()) {
        const std::size_t length = values[i].as_text().size();
        if (length > std::numeric_limits<std::size_t>::max() - text_bytes) {
          return allocation_error();
        }
        text_bytes += length;
      }
    }

    OwnedValue out;
    out.is_array_ = is_array;
    out.rows_ = rows;
    out.columns_ = columns;
    if (is_array) {
      if (count > std::numeric_limits<std::size_t>::max() / sizeof(Value)) {
        return allocation_error();
      }
      out.cells_.reset(static_cast<Value*>(std::malloc(count * sizeof(Value))));
      if (!out.cells_) {
        return allocation_error();
      }
    }
    if (text_bytes != 0U) {
      out.text_.reset(new (std::nothrow) char[text_bytes]);
      if (!out.text_) {
        return allocation_error();
      }
    }

    std::size_t text_offset = 0;
    for (std::size_t i = 0; i < count; ++i) {
      Value copied = values[i];
      if (copied.is_number() && copied.as_number() == 0.0) {
        copied = Value::number(0.0);
      } else if (copied.is_text()) {
        const std::string_view text = copied.as_text();
        if (text.empty()) {
          copied = Value::text({});
        } else {
          std::memcpy(out.text_.get() + text_offset, text.data(), text.size());
          copied = Value::text(std::string_view(out.text_.get() + text_offset, text.size()));
          text_offset += text.size();
        }
      } else if (copied.is_blank() && array_blanks_are_zero) {
        copied = Value::blank(BlankGridProjection::kValueArrayZero);
      }
      if (is_array) {
        ::new (static_cast<void*>(out.cells_.get() + i)) Value(copied);
      } else {
        out.scalar_ = copied;
      }
    }
    return out;
  }

  Value scalar_ = Value::blank();
  std::unique_ptr<Value[], ValueArrayDeleter> cells_;
  std::unique_ptr<char[]> text_;
  std::uint32_t rows_ = 0;
  std::uint32_t columns_ = 0;
  bool is_array_ = false;
};

}  // namespace detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_HOST_VALUE_OWNERSHIP_H_
