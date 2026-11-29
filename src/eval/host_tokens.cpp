// Asynchronous host-call identity, delivery and cell subscriptions.

#include "eval/host_tokens.h"

#include <algorithm>
#include <atomic>
#include <cassert>
#include <cmath>
#include <condition_variable>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <limits>
#include <memory>
#include <mutex>
#include <new>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/dep_graph.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "picture_table.h"
#include "sheet_name.h"
#include "utils/arena.h"

namespace formulon {
namespace eval {
namespace {

// Largest token id a JavaScript number holds exactly.
// @limit: engine
constexpr std::uint64_t kMaxPublicToken = (1ULL << 53U) - 1U;

Error token_error(FormulonErrorCode code, const char* message) {
  return make_error(code, message, "context=host_token");
}

Error allocation_error() {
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

Expected<void, Error> check_post_element(const Value& value) {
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
    if (wide_count != 0U && values == nullptr) {
      return token_error(FormulonErrorCode::kBindingNullPointer, "values is null");
    }
    return from_values(rows, columns, /*is_array=*/true, values, static_cast<std::size_t>(wide_count),
                       /*array_blanks_are_zero=*/true);
  }

  bool is_array() const noexcept { return is_array_; }
  std::uint32_t rows() const noexcept { return rows_; }
  std::uint32_t columns() const noexcept { return columns_; }
  std::size_t size() const noexcept { return is_array_ ? static_cast<std::size_t>(rows_) * columns_ : 1U; }
  const Value* cells() const noexcept { return is_array_ ? cells_.get() : &scalar_; }
  Value scalar_value() const noexcept { return scalar_; }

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
      auto* bytes = static_cast<char*>(arena.allocate(text.size() + 1U, alignof(char)));
      if (bytes == nullptr) {
        return Value::error(ErrorCode::Num);
      }
      std::memcpy(bytes, text.data(), text.size());
      bytes[text.size()] = '\0';
      return Value::text(std::string_view(bytes, text.size()));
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
      } else if (copied.is_picture()) {
        const PicturePayload picture = copied.as_picture();
        copied = Value::picture(PicturePayload{picture.picture_id, picture.media_id}, copied.picture_origin());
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

class KeyWriter {
 public:
  KeyWriter(char* bytes, std::size_t capacity) : bytes_(bytes), capacity_(capacity) {}

  void byte(std::uint8_t value) { raw(&value, sizeof(value)); }
  void u16(std::uint16_t value) {
    std::uint8_t bytes[2] = {static_cast<std::uint8_t>(value), static_cast<std::uint8_t>(value >> 8U)};
    raw(bytes, sizeof(bytes));
  }
  void u32(std::uint32_t value) {
    std::uint8_t bytes[4];
    for (std::size_t i = 0; i < sizeof(bytes); ++i) {
      bytes[i] = static_cast<std::uint8_t>(value >> (i * 8U));
    }
    raw(bytes, sizeof(bytes));
  }
  void u64(std::uint64_t value) {
    std::uint8_t bytes[8];
    for (std::size_t i = 0; i < sizeof(bytes); ++i) {
      bytes[i] = static_cast<std::uint8_t>(value >> (i * 8U));
    }
    raw(bytes, sizeof(bytes));
  }
  void string(std::string_view value) {
    u64(static_cast<std::uint64_t>(value.size()));
    raw(value.data(), value.size());
  }
  void raw(const void* source, std::size_t size) {
    if (size > std::numeric_limits<std::size_t>::max() - position_) {
      valid_ = false;
      return;
    }
    if (bytes_ != nullptr && size != 0U) {
      if (position_ > capacity_ || size > capacity_ - position_) {
        valid_ = false;
        return;
      }
      std::memcpy(bytes_ + position_, source, size);
    }
    position_ += size;
  }
  std::size_t size() const noexcept { return position_; }
  bool valid() const noexcept { return valid_; }

 private:
  char* bytes_;
  std::size_t capacity_;
  std::size_t position_ = 0;
  bool valid_ = true;
};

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
  std::uint64_t hash = 14695981039346656037ULL;
  for (char raw_byte : key) {
    const auto byte = static_cast<unsigned char>(raw_byte);
    hash ^= byte;
    hash *= 1099511628211ULL;
  }
  return static_cast<std::size_t>(hash);
}

thread_local bool g_in_host_result_listener = false;

}  // namespace

struct HostTokenStore::Impl {
  enum class State : std::uint8_t { kInvoking, kPending, kResolved, kEnded, kFailed, kCancelled };
  enum class SlotKind : std::uint8_t { kEmpty, kPartial, kFinal, kEnd, kPartialEnd, kFailure };

  struct Slot {
    SlotKind kind = SlotKind::kEmpty;
    OwnedValue value;
    OwnedText failure_message;
  };

  struct Record {
    std::uint64_t seq = 0;
    std::uint64_t id = 0;
    std::uint64_t entry_id = 0;
    std::uint64_t key_hash = 0;
    std::unique_ptr<char[]> key;
    std::size_t key_size = 0;
    HostRegistration* registration = nullptr;
    HostRegistration* cancel_registration = nullptr;
    HostFunctionMode mode = HostFunctionMode::kSync;
    State state = State::kInvoking;
    bool claim_open = false;
    bool read_during_claim = false;
    OwnedValue current;
    bool has_current = false;
    Slot slot;
    bool first_value_counted = false;
    bool cancel_queued = false;
    bool in_filled = false;
    bool retired = false;
    Record* filled_prev = nullptr;
    Record* filled_next = nullptr;
    Record* cancel_next = nullptr;
    Record* retired_next = nullptr;
  };

  struct ListenerGeneration {
    ResultListener callback = nullptr;
    void* user_data = nullptr;
    std::uint64_t id = 0;
    std::size_t in_flight = 0;
    bool current = false;
    ListenerGeneration* next = nullptr;
  };

  mutable std::mutex tokens_mutex;
  std::condition_variable posts_drained;
  std::condition_variable cancels_drained;
  std::unordered_map<std::uint64_t, std::unique_ptr<Record>> records_by_seq;
  std::unordered_map<std::uint64_t, Record*> records_by_id;
  std::unordered_multimap<std::size_t, Record*> records_by_key;
  std::unordered_map<CellNodeId, HostTouchSet, CellNodeIdHash> cell_touches;
  std::unordered_map<std::uint64_t, std::unordered_set<CellNodeId, CellNodeIdHash>> reverse_index;
  std::vector<HostTouchSet> suspension_bundle;
  Record* filled_head = nullptr;
  Record* filled_tail = nullptr;
  Record* cancel_head = nullptr;
  Record* cancel_tail = nullptr;
  Record* retired_head = nullptr;
  HostRegistration* free_head = nullptr;
  std::atomic<std::uint64_t> first_value_count{0};
  std::atomic<std::uint64_t> cells_with_touches{0};
  std::atomic<bool>* close_observer = nullptr;
  std::uint64_t next_seq = 1;
  std::uint64_t next_token_id = 1;
  std::size_t posts_in_flight = 0;
  std::size_t cancel_callbacks_in_flight = 0;
  std::size_t flushers_in_flight = 0;
  bool closing = false;
  bool closed = false;

  std::mutex listener_mutex;
  std::condition_variable listeners_drained;
  ListenerGeneration* listener_current = nullptr;
  ListenerGeneration* listeners = nullptr;
  std::uint64_t next_listener_id = 1;
  std::atomic<PostTestHook> pre_admission_hook{nullptr};
  void* pre_admission_user_data = nullptr;
  PostTestHook in_flight_hook = nullptr;
  void* in_flight_user_data = nullptr;

  static bool state_terminal(State state) noexcept {
    return state == State::kResolved || state == State::kEnded || state == State::kFailed || state == State::kCancelled;
  }

  static bool slot_terminal(SlotKind kind) noexcept {
    return kind == SlotKind::kFinal || kind == SlotKind::kEnd || kind == SlotKind::kPartialEnd ||
           kind == SlotKind::kFailure;
  }

  static bool terminal(const Record& record) noexcept {
    return state_terminal(record.state) || slot_terminal(record.slot.kind);
  }

  static std::string_view key_view(const Record& record) noexcept {
    return record.key_size == 0U ? std::string_view{} : std::string_view(record.key.get(), record.key_size);
  }

  void link_filled(Record& record) noexcept {
    if (record.in_filled) {
      return;
    }
    record.in_filled = true;
    record.filled_prev = filled_tail;
    record.filled_next = nullptr;
    if (filled_tail != nullptr) {
      filled_tail->filled_next = &record;
    } else {
      filled_head = &record;
    }
    filled_tail = &record;
  }

  void unlink_filled(Record& record) noexcept {
    if (!record.in_filled) {
      return;
    }
    if (record.filled_prev != nullptr) {
      record.filled_prev->filled_next = record.filled_next;
    } else {
      filled_head = record.filled_next;
    }
    if (record.filled_next != nullptr) {
      record.filled_next->filled_prev = record.filled_prev;
    } else {
      filled_tail = record.filled_prev;
    }
    record.filled_prev = nullptr;
    record.filled_next = nullptr;
    record.in_filled = false;
  }

  void queue_free_locked(HostRegistration* registration) noexcept {
    if (registration == nullptr) {
      return;
    }
    registration->release_next = free_head;
    free_head = registration;
  }

  void drop_registration_ref_locked(HostRegistration* registration) noexcept {
    if (registration == nullptr) {
      return;
    }
    assert(registration->ref_count != 0U);
    --registration->ref_count;
    if (registration->ref_count == 0U) {
      queue_free_locked(registration);
    }
  }

  void decrement_first_value_locked(Record& record) noexcept {
    if (record.first_value_counted) {
      record.first_value_counted = false;
      const std::uint64_t before = first_value_count.fetch_sub(1U, std::memory_order_relaxed);
      assert(before != 0U);
      (void)before;
    }
  }

  void queue_cancel_locked(Record& record) noexcept {
    if (record.id == 0U || record.cancel_queued) {
      decrement_first_value_locked(record);
      return;
    }
    assert(record.registration != nullptr);
    assert(record.registration->on_cancel != nullptr);
    ++record.registration->ref_count;
    record.cancel_registration = record.registration;
    record.cancel_queued = true;
    record.cancel_next = nullptr;
    if (cancel_tail != nullptr) {
      cancel_tail->cancel_next = &record;
    } else {
      cancel_head = &record;
    }
    cancel_tail = &record;
    decrement_first_value_locked(record);
  }

  void remove_key_locked(Record& record) noexcept {
    auto range = records_by_key.equal_range(static_cast<std::size_t>(record.key_hash));
    for (auto it = range.first; it != range.second; ++it) {
      if (it->second == &record) {
        records_by_key.erase(it);
        break;
      }
    }
  }

  void retire_locked(std::unordered_map<std::uint64_t, std::unique_ptr<Record>>::iterator it) noexcept {
    Record& record = *it->second;
    if (record.retired) {
      return;
    }
    record.retired = true;
    unlink_filled(record);
    remove_key_locked(record);
    if (record.id != 0U) {
      records_by_id.erase(record.id);
    }
    reverse_index.erase(record.seq);
    drop_registration_ref_locked(record.registration);
    record.registration = nullptr;
    std::unique_ptr<Record> owned = std::move(it->second);
    records_by_seq.erase(it);
    Record* raw = owned.release();
    raw->retired_next = retired_head;
    retired_head = raw;
  }

  void retire_locked(Record& record) noexcept {
    const auto it = records_by_seq.find(record.seq);
    if (it != records_by_seq.end() && it->second.get() == &record) {
      retire_locked(it);
    }
  }

  void cancel_and_retire_locked(Record& record) noexcept {
    if (!terminal(record)) {
      queue_cancel_locked(record);
      record.state = State::kCancelled;
    }
    retire_locked(record);
  }

  void invalidate_entry_locked(std::uint64_t entry_id) noexcept {
    auto it = records_by_seq.begin();
    while (it != records_by_seq.end()) {
      auto current = it++;
      Record& record = *current->second;
      if (record.entry_id == entry_id) {
        cancel_and_retire_locked(record);
      }
    }
  }

  void remove_cell_reverse_locked(CellNodeId cell, std::uint64_t seq) noexcept {
    const auto reverse = reverse_index.find(seq);
    if (reverse != reverse_index.end()) {
      reverse->second.erase(cell);
      if (reverse->second.empty()) {
        reverse_index.erase(reverse);
      }
    }
  }

  void add_cell_reverse_locked(CellNodeId cell, std::uint64_t seq) {
    const auto record = records_by_seq.find(seq);
    if (record == records_by_seq.end()) {
      return;
    }
    auto& cells = reverse_index[seq];
    cells.insert(cell);
  }

  void run_pre_admission_hook(std::uint64_t token) {
    PostTestHook hook = pre_admission_hook.load(std::memory_order_acquire);
    if (hook == nullptr) {
      return;
    }
    void* user_data = nullptr;
    {
      std::lock_guard<std::mutex> lock(tokens_mutex);
      hook = pre_admission_hook.load(std::memory_order_relaxed);
      user_data = pre_admission_user_data;
    }
    if (hook != nullptr) {
      hook(token, user_data);
    }
  }

  ListenerGeneration* unlink_listener_locked(ListenerGeneration* generation) noexcept {
    ListenerGeneration** link = &listeners;
    while (*link != nullptr && *link != generation) {
      link = &(*link)->next;
    }
    if (*link == nullptr) {
      return nullptr;
    }
    *link = generation->next;
    generation->next = nullptr;
    if (listener_current == generation) {
      listener_current = nullptr;
    }
    return generation;
  }

  void notify_listener(std::uint64_t token) {
    ListenerGeneration* generation = nullptr;
    {
      std::lock_guard<std::mutex> lock(listener_mutex);
      generation = listener_current;
      if (generation != nullptr) {
        ++generation->in_flight;
      }
    }
    if (generation == nullptr) {
      return;
    }

    const bool previous = g_in_host_result_listener;
    g_in_host_result_listener = true;
    generation->callback(token, generation->user_data);
    g_in_host_result_listener = previous;

    ListenerGeneration* retired = nullptr;
    {
      std::lock_guard<std::mutex> lock(listener_mutex);
      assert(generation->in_flight != 0U);
      --generation->in_flight;
      if (!generation->current && generation->in_flight == 0U) {
        retired = unlink_listener_locked(generation);
      }
      listeners_drained.notify_all();
    }
    delete retired;
  }
};

HostTokenStore::HostTokenStore() : impl_(new Impl()) {}

HostTokenStore::~HostTokenStore() {
  close();
}

HostTokenClaim HostTokenStore::lookup_or_claim(const HostFunctionEntry& entry, bool date1904, const HostArg* args,
                                               std::uint32_t arg_count, Arena& arena, bool allow_claim) {
  HostTokenClaim miss;
  assert(entry.spec.mode != HostFunctionMode::kSync);
  assert(arg_count == 0U || args != nullptr);

  KeyWriter counter(nullptr, 0U);
  encode_key(entry.id, date1904, args, arg_count, counter);
  if (!counter.valid()) {
    miss.value = Value::error(ErrorCode::Num);
    return miss;
  }
  char* key_bytes = static_cast<char*>(arena.allocate(counter.size(), alignof(char)));
  if (key_bytes == nullptr) {
    miss.value = Value::error(ErrorCode::Num);
    return miss;
  }
  KeyWriter writer(key_bytes, counter.size());
  encode_key(entry.id, date1904, args, arg_count, writer);
  if (!writer.valid() || writer.size() != counter.size()) {
    miss.value = Value::error(ErrorCode::Num);
    return miss;
  }
  const std::string_view probe(key_bytes, writer.size());
  const std::size_t hash = hash_key(probe);

  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  const auto range = impl_->records_by_key.equal_range(hash);
  for (auto it = range.first; it != range.second; ++it) {
    Impl::Record& record = *it->second;
    if (Impl::key_view(record) == probe) {
      HostTokenClaim found;
      found.seq = record.seq;
      found.invoke = false;
      if (record.claim_open) {
        record.read_during_claim = true;
      }
      if (record.state == Impl::State::kFailed) {
        found.value = Value::error(ErrorCode::Value);
      } else if (!record.has_current) {
        found.value = Value::error(ErrorCode::Busy);
      } else {
        found.value = record.current.materialize(arena);
      }
      return found;
    }
  }
  if (!allow_claim || impl_->closing) {
    return miss;
  }
  assert(impl_->next_seq != 0U);

  std::unique_ptr<Impl::Record> pending(new (std::nothrow) Impl::Record());
  if (!pending) {
    miss.value = Value::error(ErrorCode::Num);
    return miss;
  }
  pending->key.reset(new (std::nothrow) char[probe.size()]);
  if (!pending->key) {
    miss.value = Value::error(ErrorCode::Num);
    return miss;
  }
  if (!probe.empty()) {
    std::memcpy(pending->key.get(), probe.data(), probe.size());
  }
  pending->key_size = probe.size();
  pending->key_hash = hash;
  pending->entry_id = entry.id;
  pending->registration = entry.registration.get();
  pending->mode = entry.spec.mode;
  pending->claim_open = true;

  const std::uint64_t seq = impl_->next_seq++;
  pending->seq = seq;
  if (pending->registration != nullptr) {
    ++pending->registration->ref_count;
  }
  Impl::Record* raw = pending.get();
  impl_->records_by_seq.emplace(seq, std::move(pending));
  impl_->records_by_key.emplace(hash, raw);

  HostTokenClaim claimed;
  claimed.seq = seq;
  claimed.invoke = true;
  claimed.value = Value::error(ErrorCode::Busy);
  return claimed;
}

Expected<std::uint64_t, Error> HostTokenStore::create_token(std::uint64_t seq) {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  assert(!impl_->closing);
  const auto found = impl_->records_by_seq.find(seq);
  assert(seq != 0U);
  assert(found != impl_->records_by_seq.end());
  Impl::Record& record = *found->second;
  if (record.mode == HostFunctionMode::kSync || record.id != 0U || record.state != Impl::State::kInvoking) {
    return token_error(FormulonErrorCode::kPreconditionFailed, "host call cannot create a token in this state");
  }
  if (impl_->next_token_id > kMaxPublicToken) {
    return token_error(FormulonErrorCode::kSecurityResourceLimit, "host token id limit has been reached");
  }
  const std::uint64_t id = impl_->next_token_id++;
  record.id = id;
  record.state = Impl::State::kPending;
  record.first_value_counted = true;
  impl_->records_by_id.emplace(id, &record);
  impl_->first_value_count.fetch_add(1U, std::memory_order_relaxed);
  return id;
}

Value HostTokenStore::finish(std::uint64_t seq, HostCallOutcome outcome, bool has_result, Value immediate) {
  Expected<OwnedValue, Error> owned_result = OwnedValue::scalar(Value::error(ErrorCode::Value));
  if (outcome == HostCallOutcome::kOk && has_result) {
    owned_result = OwnedValue::from_value(immediate);
  }

  OwnedValue discarded_slot;
  OwnedText discarded_message;
  OwnedValue discarded_current;
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  assert(seq != 0U);
  const auto found = impl_->records_by_seq.find(seq);
  assert(found != impl_->records_by_seq.end());
  Impl::Record& record = *found->second;
  const bool has_token = record.id != 0U;
  const bool was_terminal = Impl::terminal(record);
  assert(!(has_result && has_token));
  record.claim_open = false;

  Value returned = Value::error(ErrorCode::Busy);
  // A token + OK finish leaves the slot alone: a later post wakes the reader.
  bool settled = true;
  if (outcome != HostCallOutcome::kOk || (!has_result && !has_token)) {
    if (record.slot.kind != Impl::SlotKind::kEmpty) {
      impl_->unlink_filled(record);
      discarded_slot = std::move(record.slot.value);
      discarded_message = std::move(record.slot.failure_message);
      record.slot.kind = Impl::SlotKind::kEmpty;
    }
    discarded_current = std::move(record.current);
    record.state = Impl::State::kFailed;
    record.current = OwnedValue::scalar(Value::error(ErrorCode::Value));
    record.has_current = true;
    if (has_token && !was_terminal) {
      impl_->queue_cancel_locked(record);
    } else if (has_token) {
      impl_->decrement_first_value_locked(record);
    }
    returned = Value::error(ErrorCode::Value);
  } else if (!has_token && !owned_result) {
    record.state = Impl::State::kResolved;
    record.current = OwnedValue::scalar(Value::error(ErrorCode::Num));
    record.has_current = true;
    returned = Value::error(ErrorCode::Num);
  } else if (!has_token) {
    record.state = Impl::State::kResolved;
    record.current = std::move(owned_result.value());
    record.has_current = true;
    returned = immediate;
  } else {
    settled = false;
  }
  if (settled && record.read_during_claim) {
    impl_->link_filled(record);
  }
  return returned;
}

Expected<void, Error> HostTokenStore::post_value(std::uint64_t token, const Value* value, bool is_final) {
  if (value == nullptr && !is_final) {
    return token_error(FormulonErrorCode::kBindingNullPointer, "value is null");
  }
  OwnedValue prepared;
  const bool valueless_end = value == nullptr;
  if (!valueless_end) {
    auto copied = OwnedValue::from_scalar(*value);
    if (!copied) {
      return copied.error();
    }
    prepared = copied.take();
  }

  OwnedValue displaced;
  std::uint64_t listener_token = 0;
  PostTestHook in_flight_hook = nullptr;
  void* in_flight_user_data = nullptr;
  impl_->run_pre_admission_hook(token);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    if (impl_->closing) {
      return token_error(FormulonErrorCode::kNotFound, "host token was not found");
    }
    const auto found = impl_->records_by_id.find(token);
    if (token == 0U || found == impl_->records_by_id.end()) {
      return token_error(FormulonErrorCode::kNotFound, "host token was not found");
    }
    Impl::Record& record = *found->second;
    if (Impl::terminal(record)) {
      return token_error(FormulonErrorCode::kNotFound, "host token is terminal");
    }
    if (record.mode == HostFunctionMode::kAsync && (!is_final || valueless_end)) {
      return token_error(FormulonErrorCode::kPreconditionFailed, "ASYNC calls accept one final value");
    }

    if (valueless_end) {
      if (record.slot.kind == Impl::SlotKind::kPartial) {
        record.slot.kind = Impl::SlotKind::kPartialEnd;
      } else {
        record.slot.kind = Impl::SlotKind::kEnd;
      }
    } else {
      if (record.slot.kind == Impl::SlotKind::kPartial) {
        displaced = std::move(record.slot.value);
      }
      record.slot.value = std::move(prepared);
      record.slot.kind = is_final ? Impl::SlotKind::kFinal : Impl::SlotKind::kPartial;
    }
    impl_->link_filled(record);
    impl_->decrement_first_value_locked(record);
    ++impl_->posts_in_flight;
    listener_token = record.id;
    in_flight_hook = impl_->in_flight_hook;
    in_flight_user_data = impl_->in_flight_user_data;
  }

  displaced = OwnedValue{};
  if (in_flight_hook != nullptr) {
    in_flight_hook(listener_token, in_flight_user_data);
  }
  impl_->notify_listener(listener_token);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    assert(impl_->posts_in_flight != 0U);
    --impl_->posts_in_flight;
    impl_->posts_drained.notify_all();
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> HostTokenStore::post_array(std::uint64_t token, std::uint32_t rows, std::uint32_t columns,
                                                 const Value* values, bool is_final) {
  const std::uint64_t count = static_cast<std::uint64_t>(rows) * columns;
  if (count != 0U && values == nullptr) {
    return token_error(FormulonErrorCode::kBindingNullPointer, "values is null");
  }
  auto copied = OwnedValue::from_array(rows, columns, values);
  if (!copied) {
    return copied.error();
  }
  OwnedValue prepared = copied.take();

  OwnedValue displaced;
  std::uint64_t listener_token = 0;
  PostTestHook in_flight_hook = nullptr;
  void* in_flight_user_data = nullptr;
  impl_->run_pre_admission_hook(token);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    if (impl_->closing) {
      return token_error(FormulonErrorCode::kNotFound, "host token was not found");
    }
    const auto found = impl_->records_by_id.find(token);
    if (token == 0U || found == impl_->records_by_id.end()) {
      return token_error(FormulonErrorCode::kNotFound, "host token was not found");
    }
    Impl::Record& record = *found->second;
    if (Impl::terminal(record)) {
      return token_error(FormulonErrorCode::kNotFound, "host token is terminal");
    }
    if (record.mode == HostFunctionMode::kAsync && !is_final) {
      return token_error(FormulonErrorCode::kPreconditionFailed, "ASYNC calls accept one final value");
    }
    if (record.slot.kind == Impl::SlotKind::kPartial) {
      displaced = std::move(record.slot.value);
    }
    record.slot.value = std::move(prepared);
    record.slot.kind = is_final ? Impl::SlotKind::kFinal : Impl::SlotKind::kPartial;
    impl_->link_filled(record);
    impl_->decrement_first_value_locked(record);
    ++impl_->posts_in_flight;
    listener_token = record.id;
    in_flight_hook = impl_->in_flight_hook;
    in_flight_user_data = impl_->in_flight_user_data;
  }

  displaced = OwnedValue{};
  if (in_flight_hook != nullptr) {
    in_flight_hook(listener_token, in_flight_user_data);
  }
  impl_->notify_listener(listener_token);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    assert(impl_->posts_in_flight != 0U);
    --impl_->posts_in_flight;
    impl_->posts_drained.notify_all();
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> HostTokenStore::post_failure(std::uint64_t token, std::optional<std::string_view> message) {
  OwnedText prepared;
  if (message.has_value()) {
    if (!sheet_names::valid_utf8(*message)) {
      return token_error(FormulonErrorCode::kBindingUtf8EncodingError, "failure message is not valid UTF-8");
    }
    if (message->empty()) {
      return token_error(FormulonErrorCode::kInvalidArgument, "failure message is empty");
    }
    auto copied = OwnedText::copy(*message);
    if (!copied) {
      return copied.error();
    }
    prepared = copied.take();
  }

  OwnedValue displaced;
  OwnedText displaced_failure;
  std::uint64_t listener_token = 0;
  PostTestHook in_flight_hook = nullptr;
  void* in_flight_user_data = nullptr;
  impl_->run_pre_admission_hook(token);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    if (impl_->closing) {
      return token_error(FormulonErrorCode::kNotFound, "host token was not found");
    }
    const auto found = impl_->records_by_id.find(token);
    if (token == 0U || found == impl_->records_by_id.end()) {
      return token_error(FormulonErrorCode::kNotFound, "host token was not found");
    }
    Impl::Record& record = *found->second;
    if (Impl::terminal(record)) {
      return token_error(FormulonErrorCode::kNotFound, "host token is terminal");
    }
    if (record.slot.kind == Impl::SlotKind::kPartial) {
      displaced = std::move(record.slot.value);
    }
    displaced_failure = std::move(record.slot.failure_message);
    record.slot.failure_message = std::move(prepared);
    record.slot.kind = Impl::SlotKind::kFailure;
    impl_->link_filled(record);
    impl_->decrement_first_value_locked(record);
    ++impl_->posts_in_flight;
    listener_token = record.id;
    in_flight_hook = impl_->in_flight_hook;
    in_flight_user_data = impl_->in_flight_user_data;
  }

  displaced = OwnedValue{};
  displaced_failure = OwnedText{};
  if (in_flight_hook != nullptr) {
    in_flight_hook(listener_token, in_flight_user_data);
  }
  impl_->notify_listener(listener_token);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    assert(impl_->posts_in_flight != 0U);
    --impl_->posts_in_flight;
    impl_->posts_drained.notify_all();
  }
  return Expected<void, Error>::Ok();
}

void HostTokenStore::set_listener(ResultListener listener, void* user_data) {
  Impl::ListenerGeneration* added = nullptr;
  std::uint64_t target_id = 0;
  if (listener != nullptr) {
    added = new Impl::ListenerGeneration();
    added->callback = listener;
    added->user_data = user_data;
  }

  Impl::ListenerGeneration* retired = nullptr;
  std::unique_lock<std::mutex> lock(impl_->listener_mutex);
  target_id = impl_->next_listener_id++;
  if (added != nullptr) {
    added->id = target_id;
    added->current = true;
    added->next = impl_->listeners;
    impl_->listeners = added;
  }
  Impl::ListenerGeneration* previous = impl_->listener_current;
  impl_->listener_current = added;
  if (previous != nullptr) {
    previous->current = false;
  }

  if (!g_in_host_result_listener) {
#if defined(__EMSCRIPTEN__) && !defined(__EMSCRIPTEN_PTHREADS__)
    for (Impl::ListenerGeneration* generation = impl_->listeners; generation != nullptr;
         generation = generation->next) {
      if (generation->id < target_id) {
        assert(generation->in_flight == 0U);
      }
    }
#else
    impl_->listeners_drained.wait(lock, [this, target_id] {
      for (Impl::ListenerGeneration* generation = impl_->listeners; generation != nullptr;
           generation = generation->next) {
        if (generation->id < target_id && generation->in_flight != 0U) {
          return false;
        }
      }
      return true;
    });
#endif
  }

  Impl::ListenerGeneration** link = &impl_->listeners;
  while (*link != nullptr) {
    Impl::ListenerGeneration* generation = *link;
    if (generation->id < target_id && generation->in_flight == 0U) {
      *link = generation->next;
      generation->next = retired;
      retired = generation;
      continue;
    }
    link = &generation->next;
  }
  lock.unlock();
  while (retired != nullptr) {
    Impl::ListenerGeneration* next = retired->next;
    delete retired;
    retired = next;
  }
}

void HostTokenStore::set_pre_admission_hook_for_testing(PostTestHook hook, void* user_data) {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  impl_->pre_admission_user_data = user_data;
  impl_->pre_admission_hook.store(hook, std::memory_order_release);
}

void HostTokenStore::set_in_flight_hook_for_testing(PostTestHook hook, void* user_data) {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  impl_->in_flight_hook = hook;
  impl_->in_flight_user_data = user_data;
}

void HostTokenStore::set_close_observer_for_testing(std::atomic<bool>* observer) {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  impl_->close_observer = observer;
}

bool HostTokenStore::has_pending() const noexcept {
  return impl_->first_value_count.load(std::memory_order_relaxed) != 0U;
}

bool HostTokenStore::has_posts() const {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  return impl_->filled_head != nullptr;
}

bool HostTokenStore::quiescent() const {
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    if (!impl_->records_by_seq.empty() || impl_->posts_in_flight != 0U || impl_->filled_head != nullptr) {
      return false;
    }
  }
  std::lock_guard<std::mutex> lock(impl_->listener_mutex);
  return impl_->listener_current == nullptr && impl_->listeners == nullptr;
}

void HostTokenStore::commit_cell(CellNodeId cell, const HostTouchSet& touches) {
  if (impl_->cells_with_touches.load(std::memory_order_relaxed) == 0U && touches.empty()) {
    return;
  }
  assert(std::is_sorted(touches.begin(), touches.end()));
  assert(std::adjacent_find(touches.begin(), touches.end()) == touches.end());

  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  const auto old = impl_->cell_touches.find(cell);
  HostTouchSet filtered;
  filtered.reserve(touches.size());
  for (const std::uint64_t seq : touches) {
    if (impl_->records_by_seq.find(seq) != impl_->records_by_seq.end()) {
      filtered.push_back(seq);
    }
  }

  if (old != impl_->cell_touches.end()) {
    assert(std::is_sorted(old->second.begin(), old->second.end()));
    auto old_seq = old->second.begin();
    auto new_seq = filtered.begin();
    while (old_seq != old->second.end() && new_seq != filtered.end()) {
      if (*old_seq < *new_seq) {
        impl_->remove_cell_reverse_locked(cell, *old_seq++);
      } else if (*new_seq < *old_seq) {
        impl_->add_cell_reverse_locked(cell, *new_seq++);
      } else {
        ++old_seq;
        ++new_seq;
      }
    }
    while (old_seq != old->second.end()) {
      impl_->remove_cell_reverse_locked(cell, *old_seq++);
    }
    while (new_seq != filtered.end()) {
      impl_->add_cell_reverse_locked(cell, *new_seq++);
    }
    if (filtered.empty()) {
      impl_->cell_touches.erase(old);
      impl_->cells_with_touches.fetch_sub(1U, std::memory_order_relaxed);
    } else {
      old->second = std::move(filtered);
    }
    return;
  }
  if (!filtered.empty()) {
    for (const std::uint64_t seq : filtered) {
      impl_->add_cell_reverse_locked(cell, seq);
    }
    impl_->cell_touches.emplace(cell, std::move(filtered));
    impl_->cells_with_touches.fetch_add(1U, std::memory_order_relaxed);
  }
}

void HostTokenStore::release_cell(CellNodeId cell) {
  if (impl_->cells_with_touches.load(std::memory_order_relaxed) == 0U) {
    return;
  }
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  const auto found = impl_->cell_touches.find(cell);
  if (found == impl_->cell_touches.end()) {
    return;
  }
  for (const std::uint64_t seq : found->second) {
    impl_->remove_cell_reverse_locked(cell, seq);
  }
  impl_->cell_touches.erase(found);
  impl_->cells_with_touches.fetch_sub(1U, std::memory_order_relaxed);
}

HostTouchSet HostTokenStore::capture_touches(CellNodeId cell) const {
  if (impl_->cells_with_touches.load(std::memory_order_relaxed) == 0U) {
    return {};
  }
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  const auto found = impl_->cell_touches.find(cell);
  return found == impl_->cell_touches.end() ? HostTouchSet{} : found->second;
}

void HostTokenStore::suspend_all_cells() {
  if (impl_->cells_with_touches.load(std::memory_order_relaxed) == 0U) {
    return;
  }
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  impl_->suspension_bundle.reserve(impl_->suspension_bundle.size() + impl_->cell_touches.size());
  for (auto& cell : impl_->cell_touches) {
    for (const std::uint64_t seq : cell.second) {
      const auto reverse = impl_->reverse_index.find(seq);
      if (reverse != impl_->reverse_index.end()) {
        reverse->second.erase(cell.first);
        if (reverse->second.empty()) {
          impl_->reverse_index.erase(reverse);
        }
      }
    }
    impl_->suspension_bundle.push_back(std::move(cell.second));
  }
  impl_->cell_touches.clear();
  impl_->cells_with_touches.store(0U, std::memory_order_relaxed);
}

void HostTokenStore::drain(RecalcEngine& engine, const PictureTable& pictures) {
  struct FailureNotice {
    std::string name;
    OwnedText message;
  };
  std::vector<OwnedValue> displaced_values;
  std::vector<FailureNotice> failures;
  std::unique_lock<std::mutex> engine_lock(engine.mutex_);
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    std::size_t count = 0;
    for (Impl::Record* record = impl_->filled_head; record != nullptr; record = record->filled_next) {
      ++count;
    }
    displaced_values.reserve(count);
    failures.reserve(count);

    Impl::Record* record = impl_->filled_head;
    while (record != nullptr) {
      Impl::Record* next = record->filled_next;
      impl_->unlink_filled(*record);
      const Impl::SlotKind slot = record->slot.kind;
      // An empty slot is a subscribers-only notification.

      if (slot == Impl::SlotKind::kPartial || slot == Impl::SlotKind::kFinal || slot == Impl::SlotKind::kPartialEnd) {
        record->slot.value.normalize_pictures(pictures);
        displaced_values.push_back(std::move(record->current));
        record->has_current = true;
        record->current = std::move(record->slot.value);
        record->state = slot == Impl::SlotKind::kPartial
                            ? Impl::State::kPending
                            : (record->mode == HostFunctionMode::kAsync ? Impl::State::kResolved : Impl::State::kEnded);
      } else if (slot == Impl::SlotKind::kEnd) {
        record->state = Impl::State::kEnded;
      } else if (slot == Impl::SlotKind::kFailure) {
        displaced_values.push_back(std::move(record->current));
        record->current = OwnedValue::scalar(Value::error(ErrorCode::Value));
        record->has_current = true;
        record->state = Impl::State::kFailed;
        FailureNotice notice;
        if (record->registration != nullptr) {
          notice.name = record->registration->name;
        }
        notice.message = std::move(record->slot.failure_message);
        failures.push_back(std::move(notice));
      }

      record->slot.kind = Impl::SlotKind::kEmpty;
      record->slot.value = OwnedValue{};
      record->slot.failure_message = OwnedText{};
      const auto subscribers = impl_->reverse_index.find(record->seq);
      if (subscribers != impl_->reverse_index.end()) {
        for (const CellNodeId cell : subscribers->second) {
          engine.mark_dirty_locked(cell);
        }
      }
      record = next;
    }
  }
  engine_lock.unlock();

  for (const FailureNotice& failure : failures) {
    engine.host_failure_log().note(failure.name, {}, {}, 1U, failure.message.view());
  }
}

void HostTokenStore::sweep() {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  impl_->suspension_bundle.clear();

  auto it = impl_->records_by_seq.begin();
  while (it != impl_->records_by_seq.end()) {
    auto current = it++;
    Impl::Record& record = *current->second;
    if (impl_->reverse_index.find(record.seq) == impl_->reverse_index.end()) {
      if (!Impl::terminal(record) && record.id != 0U) {
        impl_->queue_cancel_locked(record);
        record.state = Impl::State::kCancelled;
      }
      impl_->retire_locked(current);
    }
  }
}

void HostTokenStore::invalidate_completed() {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  auto it = impl_->records_by_seq.begin();
  while (it != impl_->records_by_seq.end()) {
    auto current = it++;
    const Impl::Record& record = *current->second;
    if (record.state == Impl::State::kFailed ||
        (record.mode == HostFunctionMode::kAsync && record.state == Impl::State::kResolved)) {
      impl_->retire_locked(current);
    }
  }
}

void HostTokenStore::detach_entry(HostFunctionEntry& entry) {
  HostRegistration* registration = entry.registration.release();
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  impl_->invalidate_entry_locked(entry.id);
  impl_->drop_registration_ref_locked(registration);
}

void HostTokenStore::flush() {
  {
    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    ++impl_->flushers_in_flight;
  }
  for (;;) {
    Impl::Record* cancellations = nullptr;
    HostRegistration* releases = nullptr;
    Impl::Record* retired = nullptr;
    {
      std::unique_lock<std::mutex> lock(impl_->tokens_mutex);
      cancellations = impl_->cancel_head;
      impl_->cancel_head = nullptr;
      impl_->cancel_tail = nullptr;
      if (cancellations != nullptr) {
        for (Impl::Record* current = cancellations; current != nullptr; current = current->cancel_next) {
          ++impl_->cancel_callbacks_in_flight;
        }
      } else {
        releases = impl_->free_head;
        impl_->free_head = nullptr;
        Impl::Record** link = &impl_->retired_head;
        while (*link != nullptr) {
          Impl::Record* current = *link;
          if (!current->cancel_queued) {
            *link = current->retired_next;
            current->retired_next = retired;
            retired = current;
          } else {
            link = &current->retired_next;
          }
        }
      }
    }

    if (cancellations != nullptr) {
      Impl::Record* current = cancellations;
      while (current != nullptr) {
        Impl::Record* next = current->cancel_next;
        current->cancel_next = nullptr;
        HostRegistration* registration = current->cancel_registration;
        if (registration != nullptr && registration->on_cancel != nullptr) {
          detail::HostCallbackScope scope;
          registration->on_cancel(current->id, registration->user_data);
        }
        {
          std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
          if (registration != nullptr) {
            impl_->drop_registration_ref_locked(registration);
          }
          current->cancel_registration = nullptr;
          current->cancel_queued = false;
          assert(impl_->cancel_callbacks_in_flight != 0U);
          --impl_->cancel_callbacks_in_flight;
          impl_->cancels_drained.notify_all();
        }
        current = next;
      }
      continue;
    }

    while (releases != nullptr) {
      HostRegistration* next = releases->release_next;
      releases->release_next = nullptr;
      HostRegistration::destroy(releases);
      releases = next;
    }
    while (retired != nullptr) {
      Impl::Record* next = retired->retired_next;
      delete retired;
      retired = next;
    }

    std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
    bool has_ready_retired = false;
    for (Impl::Record* current = impl_->retired_head; current != nullptr; current = current->retired_next) {
      has_ready_retired = has_ready_retired || !current->cancel_queued;
    }
    if (impl_->cancel_head == nullptr && impl_->free_head == nullptr && !has_ready_retired) {
      assert(impl_->flushers_in_flight != 0U);
      --impl_->flushers_in_flight;
      impl_->cancels_drained.notify_all();
      return;
    }
  }
}

void HostTokenStore::close() {
  assert(!g_in_host_result_listener);
  {
    std::unique_lock<std::mutex> lock(impl_->tokens_mutex);
    if (impl_->closed) {
      return;
    }
    impl_->closing = true;
    auto it = impl_->records_by_seq.begin();
    while (it != impl_->records_by_seq.end()) {
      auto current = it++;
      Impl::Record& record = *current->second;
      if (!Impl::terminal(record) && record.id != 0U) {
        impl_->queue_cancel_locked(record);
        record.state = Impl::State::kCancelled;
      }
      impl_->retire_locked(current);
    }
    impl_->cell_touches.clear();
    impl_->reverse_index.clear();
    impl_->suspension_bundle.clear();
    impl_->cells_with_touches.store(0U, std::memory_order_relaxed);
    if (impl_->close_observer != nullptr) {
      impl_->close_observer->store(true, std::memory_order_release);
    }
#if defined(__EMSCRIPTEN__) && !defined(__EMSCRIPTEN_PTHREADS__)
    // Single-threaded WASM cannot have an admitted post on another thread.
    assert(impl_->posts_in_flight == 0U);
#else
    impl_->posts_drained.wait(lock, [this] { return impl_->posts_in_flight == 0U; });
#endif
  }

  Impl::ListenerGeneration* old = nullptr;
  {
    std::unique_lock<std::mutex> lock(impl_->listener_mutex);
    impl_->listener_current = nullptr;
    for (Impl::ListenerGeneration* generation = impl_->listeners; generation != nullptr;
         generation = generation->next) {
      generation->current = false;
    }
#if defined(__EMSCRIPTEN__) && !defined(__EMSCRIPTEN_PTHREADS__)
    // Single-threaded WASM cannot have a listener running on another thread.
    for (Impl::ListenerGeneration* generation = impl_->listeners; generation != nullptr;
         generation = generation->next) {
      assert(generation->in_flight == 0U);
    }
#else
    impl_->listeners_drained.wait(lock, [this] {
      for (Impl::ListenerGeneration* generation = impl_->listeners; generation != nullptr;
           generation = generation->next) {
        if (generation->in_flight != 0U) {
          return false;
        }
      }
      return true;
    });
#endif
    old = impl_->listeners;
    impl_->listeners = nullptr;
  }
  while (old != nullptr) {
    Impl::ListenerGeneration* next = old->next;
    delete old;
    old = next;
  }
  flush();
  {
    std::unique_lock<std::mutex> lock(impl_->tokens_mutex);
#if defined(__EMSCRIPTEN__) && !defined(__EMSCRIPTEN_PTHREADS__)
    assert(impl_->cancel_callbacks_in_flight == 0U);
    assert(impl_->flushers_in_flight == 0U);
#else
    impl_->cancels_drained.wait(
        lock, [this] { return impl_->cancel_callbacks_in_flight == 0U && impl_->flushers_in_flight == 0U; });
#endif
    impl_->closed = true;
  }
}

void HostTokenStore::set_next_token_id_for_testing(std::uint64_t next_id) {
  std::lock_guard<std::mutex> lock(impl_->tokens_mutex);
  assert(impl_->records_by_id.empty());
  impl_->next_token_id = next_id;
}

}  // namespace eval
}  // namespace formulon
