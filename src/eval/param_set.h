//
// Named sets of argument positions, shared by the eager function table (`FunctionDef`) and the lazy dispatch
// table (`LazyEntry`) so a per-position property has one spelling on both sides.
//

#ifndef FORMULON_EVAL_PARAM_SET_H_
#define FORMULON_EVAL_PARAM_SET_H_

#include <cstddef>
#include <cstdint>

namespace formulon {
namespace eval {

/// A set of parameter positions (0-based) of a function: an index into `kParamSets`.
enum class ParamSet : std::uint8_t {
  kNone,
  kFirst,           ///< 0
  kSecond,          ///< 1
  kFirstAndSecond,  ///< 0, 1
  kThird,           ///< 2
  kFirstAndThird,   ///< 0, 2
  kSecondAndThird,  ///< 1, 2
  kFirstThree,      ///< 0, 1, 2
  kAllButFirst,     ///< 1, 2, ...
  kEven,            ///< 0, 2, 4, ...
  kEvenFromThird,   ///< 2, 4, 6, ...
  kOdd,             ///< 1, 3, 5, ...
  kFirstAndOdd,     ///< 0, 1, 3, 5, ...
  kFourthOn,        ///< 3, 4, ...
  kFourthOnByForm,  ///< 3, 4, ... when the first argument is a function number 1-13, else none (resolved per call)
  kAll,             ///< every position
  kThirdOn,         ///< 2, 3, ...
  kFourthFifthAndEighth,         ///< 3, 4, 7
  kFifthSixthEighthAndEleventh,  ///< 4, 5, 7, 10
  kFirstFourthAndFifth,          ///< 0, 3, 4
  kFifthOn,                      ///< 4, 5, ...
  kAllButSecond,                 ///< 0, 2, 3, ...
};

/// Which positions from `ParamMask::tail_from` on belong to a set.
enum class TailRule : std::uint8_t { kNone, kAll, kEven, kOdd };

/// The positions of one `ParamSet`: `prefix` bit i is position i below `tail_from`; `tail` covers the rest.
struct ParamMask {
  std::uint32_t prefix;
  std::uint8_t tail_from;
  TailRule tail;
};

/// One row per `ParamSet` enumerator, in enumerator order.
inline constexpr ParamMask kParamSets[] = {
    {0x0U, 24U, TailRule::kNone},    // kNone
    {0x1U, 24U, TailRule::kNone},    // kFirst
    {0x2U, 24U, TailRule::kNone},    // kSecond
    {0x3U, 24U, TailRule::kNone},    // kFirstAndSecond
    {0x4U, 24U, TailRule::kNone},    // kThird
    {0x5U, 24U, TailRule::kNone},    // kFirstAndThird
    {0x6U, 24U, TailRule::kNone},    // kSecondAndThird
    {0x7U, 24U, TailRule::kNone},    // kFirstThree
    {0x0U, 1U, TailRule::kAll},      // kAllButFirst
    {0x0U, 0U, TailRule::kEven},     // kEven
    {0x0U, 2U, TailRule::kEven},     // kEvenFromThird
    {0x0U, 0U, TailRule::kOdd},      // kOdd
    {0x1U, 1U, TailRule::kOdd},      // kFirstAndOdd
    {0x0U, 3U, TailRule::kAll},      // kFourthOn
    {0x0U, 3U, TailRule::kAll},      // kFourthOnByForm
    {0x0U, 0U, TailRule::kAll},      // kAll
    {0x0U, 2U, TailRule::kAll},      // kThirdOn
    {0x98U, 24U, TailRule::kNone},   // kFourthFifthAndEighth
    {0x4B0U, 24U, TailRule::kNone},  // kFifthSixthEighthAndEleventh
    {0x19U, 24U, TailRule::kNone},   // kFirstFourthAndFifth
    {0x0U, 4U, TailRule::kAll},      // kFifthOn
    {0x1U, 2U, TailRule::kAll},      // kAllButSecond
};

static_assert(sizeof(kParamSets) / sizeof(kParamSets[0]) == static_cast<std::size_t>(ParamSet::kAllButSecond) + 1U,
              "one kParamSets row per ParamSet enumerator");

/// True when position `index` (0-based) belongs to `set`.
constexpr bool param_in_set(ParamSet set, std::uint32_t index) noexcept {
  const ParamMask& mask = kParamSets[static_cast<std::uint8_t>(set)];
  if (index < mask.tail_from) {
    return index < 32U && ((mask.prefix >> index) & 1U) != 0U;
  }
  switch (mask.tail) {
    case TailRule::kNone:
      return false;
    case TailRule::kAll:
      return true;
    case TailRule::kEven:
      return index % 2U == 0U;
    case TailRule::kOdd:
      return index % 2U == 1U;
  }
  return false;
}

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_PARAM_SET_H_
