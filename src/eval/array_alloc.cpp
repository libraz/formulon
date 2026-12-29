
#include "eval/array_alloc.h"

#include <cstddef>
#include <cstdint>

#include "eval/error_origin.h"
#include "eval/tail_array.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/checked_mul.h"
#include "value.h"

namespace formulon {
namespace eval {

ArrayValue* allocate_array_value(std::uint32_t rows, std::uint32_t cols, Arena& arena, Value*& out_buffer,
                                 std::uint64_t max_cells) {
  out_buffer = nullptr;
  if (rows == 0U || cols == 0U || rows > Sheet::kMaxRows || cols > Sheet::kMaxCols) {
    return nullptr;
  }
  if (abandons_formula(rows, cols)) {
    return nullptr;
  }
  const auto total = checked_mul_size_t(rows, cols);
  if (!total || static_cast<std::uint64_t>(total.value()) > max_cells) {
    return nullptr;
  }
  Value* buffer = arena.create_array<Value>(total.value());
  if (buffer == nullptr) {
    return nullptr;
  }
  ArrayValue* out = arena.create<ArrayValue>();
  if (out == nullptr) {
    return nullptr;
  }
  out->rows = rows;
  out->cols = cols;
  out->cells = buffer;
  out_buffer = buffer;
  return out;
}

ArrayValue* allocate_derived_array_value(std::uint32_t rows, std::uint32_t cols, Arena& arena, Value*& out_buffer) {
  return allocate_array_value(rows, cols, arena, out_buffer, kMaxDerivedArrayCells);
}

Value build_array_cells(std::uint32_t rows, std::uint32_t cols, Arena& arena, void (*fill)(Value* cells, void* ctx),
                        void* ctx, std::uint64_t max_cells) {
  Value* cells = nullptr;
  ArrayValue* out = allocate_array_value(rows, cols, arena, cells, max_cells);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  fill(cells, ctx);
  return Value::array(out);
}

Value build_array_by_cell(std::uint32_t rows, std::uint32_t cols, Arena& arena,
                          Value (*at)(std::uint32_t row, std::uint32_t col, const void* ctx), const void* ctx,
                          std::uint64_t max_cells) {
  return build_array_value(
      rows, cols, arena,
      [&](Value* cells) {
        for (std::uint32_t r = 0; r < rows; ++r) {
          for (std::uint32_t c = 0; c < cols; ++c) {
            *cells++ = at(r, c, ctx);
          }
        }
      },
      max_cells);
}

ArrayValue* array_from_values(std::uint32_t rows, std::uint32_t cols, const Value* values, std::size_t count,
                              Arena& arena) {
  Value* buffer = nullptr;
  ArrayValue* arr = allocate_derived_array_value(rows, cols, arena, buffer);
  if (arr == nullptr) {
    return nullptr;
  }
  const std::size_t total = static_cast<std::size_t>(rows) * static_cast<std::size_t>(cols);
  for (std::size_t i = 0; i < total; ++i) {
    buffer[i] = i < count ? values[i] : Value::blank();
  }
  return arr;
}

Value map_array_cells(const ArrayValue& in, Value (*fn)(const Value& cell, void* ctx), void* ctx, Arena& arena) {
  Value* cells = nullptr;
  ArrayValue* out = allocate_derived_array_value(in.rows, in.cols, arena, cells);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  const std::size_t count = static_cast<std::size_t>(in.rows) * in.cols;
  for (std::size_t i = 0; i < count; ++i) {
    cells[i] = fn(in.cells[i], ctx);
  }
  return Value::array(out);
}

const TailArray* make_tail_array(Arena& arena, std::uint32_t rows, std::uint32_t cols, std::uint32_t head,
                                 TailAxis axis, const Value* cells, const Value* tail, bool from_reference) {
  // A reference read is no evaluated array; an operation's result is.
  if (!from_reference && abandons_formula(rows, cols)) {
    return nullptr;
  }
  return arena.create<TailArray>(TailArray{rows, cols, head, axis, cells, tail, from_reference});
}

Shaped make_reference_tail(Arena& arena, std::uint32_t rows, std::uint32_t cols, std::uint32_t head, TailAxis axis,
                           const Value* cells) {
  const std::uint32_t tail_len = axis == TailAxis::kRows ? cols : rows;
  Value* tail = arena.create_array<Value>(tail_len);
  if (tail == nullptr) {
    return Shaped{Value::error(ErrorCode::Num), nullptr};
  }
  for (std::uint32_t i = 0; i < tail_len; ++i) {
    tail[i] = Value::blank(BlankGridProjection::kReferenceGridZero);
  }
  Shaped out;
  out.tail_array = make_tail_array(arena, rows, cols, head, axis, cells, tail, /*from_reference=*/true);
  if (out.tail_array == nullptr) {
    return Shaped{Value::error(ErrorCode::Num), nullptr};
  }
  return out;
}

const Value& tail_array_at(const TailArray& ta, std::uint32_t r, std::uint32_t c) {
  if (ta.axis == TailAxis::kRows) {
    return r < ta.head ? ta.cells[static_cast<std::size_t>(r) * ta.cols + c] : ta.tail[c];
  }
  return c < ta.head ? ta.cells[static_cast<std::size_t>(r) * ta.head + c] : ta.tail[r];
}

Value first_tail_error(const TailArray& ta) {
  const auto first_error = [](const Value* cells, std::size_t count) {
    for (std::size_t i = 0; i < count; ++i) {
      if (cells[i].is_error()) {
        return cells[i];
      }
    }
    return Value::blank();
  };
  if (ta.axis == TailAxis::kRows) {
    const Value head = first_error(ta.cells, static_cast<std::size_t>(ta.head) * ta.cols);
    return head.is_error() || ta.head >= ta.rows ? head : first_error(ta.tail, ta.cols);
  }
  for (std::uint32_t r = 0; r < ta.rows; ++r) {
    const Value head = first_error(ta.cells + static_cast<std::size_t>(r) * ta.head, ta.head);
    if (head.is_error()) {
      return head;
    }
    if (ta.head < ta.cols && ta.tail[r].is_error()) {
      return ta.tail[r];
    }
  }
  return Value::blank();
}

Value densify(const Shaped& s, Arena& arena) {
  if (s.tail_array == nullptr) {
    return s.value;
  }
  const TailArray& ta = *s.tail_array;
  if (ta.from_reference && static_cast<std::uint64_t>(ta.rows) * ta.cols > kMaxRangeExpansionCells) {
    note_unknown_error_origin();
    return Value::error(ErrorCode::Calc);
  }
  Value* buffer = nullptr;
  ArrayValue* arr = allocate_derived_array_value(ta.rows, ta.cols, arena, buffer);
  if (arr == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  for (std::uint32_t r = 0; r < ta.rows; ++r) {
    for (std::uint32_t c = 0; c < ta.cols; ++c) {
      buffer[static_cast<std::size_t>(r) * ta.cols + c] = tail_array_at(ta, r, c);
    }
  }
  return Value::array(arr);
}

}  // namespace eval
}  // namespace formulon
