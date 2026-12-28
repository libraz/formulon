//
// Cross-kind ordering and display helpers shared by every TU in the
// pivot evaluator. Header-only because the comparator (`ValueLess`) is
// the key type of `std::map<Value, HierNode, ValueLess>` and the
// hierarchy builder, filter engine, and aggregator all need to render
// the same labels via `display_string`.
//
// Excel's default sort on a row/column field is ascending by the
// field's display value. The cache stores discrete values as the typed
// `Value` they came from, so we need a total order that:
//
//   * groups same-kind values together (so we don't interleave numbers
//     into strings);
//   * sorts numerically within `Number`;
//   * sorts `Text` at the dynamic collation strength of the profile set by
//     `pivot::evaluate`'s `ScopedEvalProfile`, which is also what makes two
//     items one;
//   * is total across kinds so `std::map` stays well-formed.
//
// Kind ordering: Number < Text < Bool < Error < everything else, sourced
// from the shared `excel_kind_rank` so the pivot comparator and the
// GROUPBY / SORT comparator (`eval/groupby_pivotby/common.cpp`) cannot drift
// on the relative position of Bool vs Text. The cache only ever produces the
// first four kinds for discrete fields, but the fall-through keeps the
// comparator total in case a future cache field surfaces an Array or similar.

#ifndef FORMULON_PIVOT_VALUE_ORDER_H_
#define FORMULON_PIVOT_VALUE_ORDER_H_

#include <cassert>
#include <cmath>
#include <cstdint>
#include <deque>
#include <string>
#include <string_view>

#include "eval/collation.h"
#include "eval/eval_profile_scope.h"
#include "utils/double_format.h"
#include "utils/error.h"
#include "value.h"
#include "value_sort_order.h"

namespace formulon::pivot {

inline bool value_less(const Value& a, const Value& b) noexcept {
  const int ra = excel_kind_rank(a.kind());
  const int rb = excel_kind_rank(b.kind());
  if (ra != rb) {
    return ra < rb;
  }
  switch (a.kind()) {
    case ValueKind::Number: {
      const double av = a.as_number();
      const double bv = b.as_number();
      const bool a_nan = std::isnan(av);
      const bool b_nan = std::isnan(bv);
      if (a_nan != b_nan) {
        return !a_nan;
      }
      // Treat NaNs as one class after all numeric values; infinities retain
      // their ordinary numeric order.
      return !a_nan && av < bv;
    }
    case ValueKind::Bool:
      // false < true.
      return !a.as_boolean() && b.as_boolean();
    case ValueKind::Text:
      // Same strength as the GROUPBY / SORT comparator.
      assert(eval::eval_profile_scope_active());
      return eval::collate(a.as_text(), b.as_text(), eval::current_eval_profile(), eval::CollationStrength::kDynamic) <
             0;
    case ValueKind::Error:
      return static_cast<std::uint16_t>(a.as_error()) < static_cast<std::uint16_t>(b.as_error());
    default:
      // Same kind, no in-kind ordering defined — treat as equal.
      return false;
  }
}

struct ValueLess {
  bool operator()(const Value& a, const Value& b) const noexcept { return value_less(a, b); }
};

/// True when neither value orders before the other, i.e. they are one item.
inline bool same_value(const Value& a, const Value& b) noexcept {
  return !value_less(a, b) && !value_less(b, a);
}

/// A pivot item as the axis tells items apart: its cache value and, for a number, whether the cache holds it as a
/// date. A number and a date of one serial are two items; every other value is its own identity.
struct ItemIdentity {
  Value value;
  bool is_date = false;
};

/// `value_less`, except that every plain number orders before every date, whatever their serials.
inline bool identity_less(const ItemIdentity& a, const ItemIdentity& b) noexcept {
  if (a.value.is_number() && b.value.is_number() && a.is_date != b.is_date) {
    return b.is_date;
  }
  return value_less(a.value, b.value);
}

struct ItemIdentityLess {
  bool operator()(const ItemIdentity& a, const ItemIdentity& b) const noexcept { return identity_less(a, b); }
};

/// True when neither identity orders before the other, i.e. they are one item.
inline bool same_identity(const ItemIdentity& a, const ItemIdentity& b) noexcept {
  return !identity_less(a, b) && !identity_less(b, a);
}

/// `value_less`'s text order as a key, built under the same profile: bytewise (`text_order_key_less`) it orders as
/// the `collate` call above does (`eval::collation_key`), so a text compared many times is collated once.
inline std::string text_order_key(std::string_view text) {
  assert(eval::eval_profile_scope_active());
  return eval::collation_key(text, eval::current_eval_profile(), eval::CollationStrength::kDynamic);
}

/// Whether text key `a` orders before text key `b`; both from `text_order_key`.
inline bool text_order_key_less(std::string_view a, std::string_view b) noexcept {
  return eval::collate_key_compare(a, b) < 0;
}

/// Renders a cache `Value` to the same string that would appear in a
/// `PivotItem::name`. Mirrors what the OOXML reader would have written
/// out: numbers as their canonical decimal, bools as TRUE/FALSE, errors
/// as their `#…` token, blanks as the empty string. Sufficient for
/// matching against `PivotItem::name`; not a display format.
inline std::string display_string(const Value& v) {
  switch (v.kind()) {
    case ValueKind::Blank:
      return std::string{};
    case ValueKind::Number: {
      // Use the shared shortest-round-trip renderer rather than
      // `std::to_string`, which appends six fixed decimals and used to make
      // a numeric item named "1.5" fail to match GETPIVOTDATA's label.
      // It also avoids casting large doubles to long long.
      std::string out;
      format_double(out, v.as_number());
      return out;
    }
    case ValueKind::Bool:
      return v.as_boolean() ? "TRUE" : "FALSE";
    case ValueKind::Text:
      return std::string{v.as_text()};
    case ValueKind::Error:
      return std::string{display_name(v.as_error())};
    default:
      return std::string{};
  }
}

/// Copies `text` into `storage` and returns a text `Value` viewing the copy.
/// The deque keeps the view valid across later appends.
inline Value intern_text(std::deque<std::string>& storage, std::string_view text) {
  storage.emplace_back(text);
  return Value::text(storage.back());
}

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_VALUE_ORDER_H_
