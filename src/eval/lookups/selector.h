// Row / column selectors shared by INDEX and CHOOSE: a scalar or an array
// argument viewed as a broadcastable grid, and its cells decoded to 1-based
// positions. Header-only so the per-element loops in both TUs inline them.

#ifndef FORMULON_EVAL_LOOKUPS_SELECTOR_H_
#define FORMULON_EVAL_LOOKUPS_SELECTOR_H_

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <vector>

#include "eval/coerce.h"
#include "eval/tree_walker/broadcast.h"
#include "utils/error.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace lookup_selector {

// A selector is either a scalar or an already materialised value array. The
// lazy lookup implementations keep these two cases separate so that a
// scalar INDEX / CHOOSE call retains its historical short-circuit and result
// shape, while an array selector can use the same row-major broadcast rules
// as the dynamic-array dispatcher without re-evaluating its AST. A scalar is
// a 1x1 view onto `value`, which must outlive the view.
using SelectorView = ArrayView;

inline SelectorView make_selector_view(const Value& value) {
  if (!value.is_array()) {
    return SelectorView{1U, 1U, &value};
  }
  const ArrayValue* array = value.as_array();
  return SelectorView{array->rows, array->cols, array->cells};
}

// Returns the value supplied by a selector at an output coordinate. A
// non-1 selector axis shorter than the output rectangle is a lane-local
// #N/A, rather than a global shape error. `missing` distinguishes that
// synthetic #N/A from an actual error cell, which keeps the precedence logic
// in the INDEX compositor explicit.
inline Value selector_at(const SelectorView& selector, std::uint32_t row, std::uint32_t col, bool* missing) {
  const Value* cell = broadcast_cell(selector, row, col);
  *missing = cell == nullptr;
  return cell != nullptr ? *cell : Value::error(ErrorCode::NA);
}

inline std::uint32_t selector_rows(const SelectorView& row, const SelectorView& col) {
  return std::max(row.rows, col.rows);
}

inline std::uint32_t selector_cols(const SelectorView& row, const SelectorView& col) {
  return std::max(row.cols, col.cols);
}

enum class IndexAxisState : std::uint8_t { kValid, kError };

// INDEX snaps a selector within `kNearIntegerSnap` of an integer before
// truncating; CHOOSE truncates its index directly, array or scalar.
enum class IndexSnap : std::uint8_t { kNearInteger, kNone };

// Which number-domain check a numeric selector failed.
enum class IndexFault : std::uint8_t { kNone, kNegative, kBeyond };

struct DecodedIndex {
  IndexAxisState state = IndexAxisState::kValid;
  std::uint32_t index = 0U;
  // The error the selector answers; an error selector as it was read.
  Value error = Value::error(ErrorCode::Value);
  // A negative selector (#VALUE!) outranks one past every source dimension (a bounds #REF!).
  IndexFault fault = IndexFault::kNone;
};

inline DecodedIndex decode_index_cell(const Value& value, IndexSnap snap) {
  if (value.is_error()) {
    return DecodedIndex{IndexAxisState::kError, 0U, value};
  }
  auto number = coerce_to_number(value);
  if (!number) {
    return DecodedIndex{IndexAxisState::kError, 0U, Value::error(number.error())};
  }
  const double original = number.value();
  // The lower bound applies after the snap and the truncation toward zero,
  // so anything in (-1, 1) selects the whole spanned dimension.
  const double raw = truncate_index(snap == IndexSnap::kNearInteger ? snap_near_integer(original) : original);
  if (raw < 0.0) {
    return DecodedIndex{IndexAxisState::kError, 0U, Value::error(ErrorCode::Value), IndexFault::kNegative};
  }
  // Avoid an implementation-defined narrowing conversion for a gigantic
  // finite selector. All admitted source dimensions are far below this
  // bound, so the eventual result is the ordinary INDEX #REF! domain error.
  if (raw > static_cast<double>(std::numeric_limits<std::uint32_t>::max())) {
    return DecodedIndex{IndexAxisState::kError, 0U, Value::error(ErrorCode::Ref), IndexFault::kBeyond};
  }
  return DecodedIndex{IndexAxisState::kValid, static_cast<std::uint32_t>(raw)};
}

// Decodes scalar `row_num` / `col_num` selectors; `col` stays 0 when
// `col_num` was not given. Returns false with the first selector error; a
// row past the bounds yields to a negative column, as Excel tests both signs
// before the bounds.
inline bool decode_row_col(const Value& row_val, const Value& col_val, bool col_explicit, DecodedIndex* row,
                           DecodedIndex* col, Value* out_err) {
  *row = decode_index_cell(row_val, IndexSnap::kNearInteger);
  if (row->state == IndexAxisState::kError) {
    *out_err = row->error;
    if (row->fault == IndexFault::kBeyond && col_explicit) {
      const DecodedIndex col_first = decode_index_cell(col_val, IndexSnap::kNearInteger);
      if (col_first.fault == IndexFault::kNegative) {
        *out_err = col_first.error;
      }
    }
    return false;
  }
  *col = DecodedIndex{};
  if (col_explicit) {
    *col = decode_index_cell(col_val, IndexSnap::kNearInteger);
    if (col->state == IndexAxisState::kError) {
      *out_err = col->error;
      return false;
    }
  }
  return true;
}

inline std::vector<DecodedIndex> decode_selector(const SelectorView& selector, IndexSnap snap) {
  const std::size_t count = static_cast<std::size_t>(selector.rows) * selector.cols;
  std::vector<DecodedIndex> decoded;
  decoded.reserve(count);
  for (std::size_t i = 0; i < count; ++i) {
    decoded.push_back(decode_index_cell(selector.cells[i], snap));
  }
  return decoded;
}

// The decoded counterpart of `selector_at`: `decoded` runs parallel to the
// selector's cells, so the supplying cell's offset indexes it.
inline const DecodedIndex& decoded_selector_at(const SelectorView& selector, const std::vector<DecodedIndex>& decoded,
                                               std::uint32_t row, std::uint32_t col, bool* missing) {
  const Value* cell = broadcast_cell(selector, row, col);
  *missing = cell == nullptr;
  if (cell == nullptr) {
    static const DecodedIndex kMissing{IndexAxisState::kError, 0U, Value::error(ErrorCode::NA)};
    return kMissing;
  }
  return decoded[static_cast<std::size_t>(cell - selector.cells)];
}

}  // namespace lookup_selector
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_LOOKUPS_SELECTOR_H_
