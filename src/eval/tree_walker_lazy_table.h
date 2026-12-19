//
// Lazy-dispatch seam between `tree_walker.cpp` and the per-family lazy-impl
// translation units.
//
// Why this header exists: the dispatch table itself (a constexpr array
// mapping canonical UPPERCASE function names to `LazyImpl` pointers) used
// to live at the top of `tree_walker.cpp`. The table forced
// `tree_walker.cpp` to `#include` every per-family header (30+ entries),
// which made the evaluator's main TU a hot rebuild target whenever a
// single new lazy function was added. By moving the table into its own
// TU (`tree_walker_lazy_table.cpp`) and exposing only the two narrow
// hooks below, adding a new lazy entry only rebuilds:
//   - the family TU that owns the new impl, and
//   - `tree_walker_lazy_table.cpp`.
// `tree_walker.cpp` itself is untouched.
//
// Both functions are stateless and thread-safe. `find_lazy_impl` is
// case-insensitive on ASCII (matches `case_insensitive_eq` semantics).

#ifndef FORMULON_EVAL_TREE_WALKER_LAZY_TABLE_H_
#define FORMULON_EVAL_TREE_WALKER_LAZY_TABLE_H_

#include <cstddef>
#include <cstdint>
#include <string_view>

#include "eval/function_registry.h"
#include "eval/lazy_impls.h"

namespace formulon {
namespace eval {

/// Result-shape policy used by the partial-recalculation potential-producer
/// index.  Lazy forms are kept in the same table as their dispatch function
/// so shape metadata cannot silently drift away from evaluation semantics.
enum class LazyResultShape : std::uint8_t {
  kNotLazy,
  kScalar,
  kBroadcast,
  kArray,
  kReduce,
};

/// What a lazy form's call may return when it is a reference.
enum class RefResult : std::uint8_t {
  kNone,           ///< Never a reference.
  kBuilds,         ///< Builds a reference from its arguments (OFFSET, INDIRECT).
  kArg0,           ///< Returns a part of its first argument's reference (INDEX, TAKE, ...).
  kTrimmed,        ///< Rebuilds its first argument from its populated extent (TRIMRANGE).
  kProjected,      ///< Projects its argument onto the formula cell (SINGLE).
  kIfBranch,       ///< The chosen branch of IF.
  kChooseValue,    ///< The chosen value of CHOOSE.
  kIfsValue,       ///< The chosen value of IFS.
  kSwitchResult,   ///< The matched result of SWITCH.
  kXlookupResult,  ///< The return array element of XLOOKUP.
};

/// A set of parameter positions (0-based) of a lazy form: an index into `kParamSets`.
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

/// How a lone value (neither a reference nor an array) in a scalar-policy
/// parameter is answered.
enum class ScalarArg : std::uint8_t {
  kAccept,
  kRejectValue,          ///< #VALUE!
  kRejectNA,             ///< #N/A
  kRejectNum,            ///< #NUM!
  kRejectDiv0,           ///< #DIV/0!
  kRejectNAOrTextValue,  ///< #N/A, or #VALUE! for text
  kRejectTextValue,      ///< #VALUE! for text; any other lone value is read
  kDeferNAOrTextValue,   ///< #VALUE! for text; else read as a 1x1 array, #N/A if the impl succeeds
};

/// `LazyEntry::min_arity` / `max_arity` value of an open argument list.
inline constexpr std::uint8_t kLazyVariadic = 0xFF;

/// One row of the lazy dispatch table.
struct LazyEntry {
  const char* name;  // canonical UPPERCASE
  LazyImpl impl;
  // Unannotated lazy forms are conservatively array-capable. A new lazy
  // implementation must opt into kScalar/kReduce/kBroadcast only after its
  // return paths have been checked; this prevents a catalog addition from
  // creating a silent partial-recalc false negative.
  LazyResultShape shape = LazyResultShape::kArray;
  // Written argument counts Excel accepts at entry, as `FunctionDef`'s
  // min_arity / max_arity (`kLazyVariadic` for an open list). The impl still
  // checks its own arguments.
  std::uint8_t min_arity;
  std::uint8_t max_arity;
  RefResult ref_result = RefResult::kNone;
  ParamSet ref_params = ParamSet::kNone;   // parameters that take only a reference
  ParamSet grid_params = ParamSet::kNone;  // parameters read through `grid_sel`; the rest are kElementError
  GridArg grid_sel = GridArg::kElementError;
  ParamSet scalar_params = ParamSet::kNone;  // parameters under the lone-value policy
  ScalarArg scalar_error = ScalarArg::kAccept;
  ParamSet lift_params = ParamSet::kNone;  // value parameters evaluated once to join the lift
  // Value parameters over whose array argument the impl itself lifts the call. Declarative only:
  // dispatch never reads it; spill_potential does, and a table drift test holds the impls to it.
  ParamSet value_lifts = ParamSet::kNone;
  // Value parameters that pass the error elements of a computed array or of two or more elements into the call's
  // result unstamped, and read a one-element reference or scalar as a value.
  ParamSet pass_params = ParamSet::kNone;
  // Analysis-ToolPak single-value arguments: a reference of more than one cell in a value position is a plain
  // #VALUE!, not an array to lift over. The family-local spellings (DateEntry::analysis_toolpak, read_rate_value,
  // atp_arg_error) carry the boolean and omitted-slot rules, not this one.
  bool analysis_toolpak = false;
};

static_assert(sizeof(LazyEntry) == (sizeof(void*) == 8 ? 32 : 24), "LazyEntry must not grow");

/// Returns the row for `name` (canonical UPPERCASE, case-insensitive), or
/// nullptr when it is not a lazy form.
const LazyEntry* find_lazy_entry(std::string_view name) noexcept;

/// Whether an error element argument `index` (0-based) carries into `entry`'s array result passes through
/// unstamped. Grid-keeping and reshaping parameters pass their elements, and so does every `pass_params`
/// position; every other parameter whose received error the call stamps stamps it per element.
bool passes_error_elements(const LazyEntry& entry, std::uint32_t index) noexcept;

/// Whether argument `index` (0-based) of `entry` is read as a value when it is one element (a one-cell reference or
/// a scalar), an error it holds then being received by the call: a `pass_params`, `kKeepRef` or `kReshapeValue`
/// position. A computed array, one element or more, passes its error elements unstamped.
bool reads_one_element_as_value(const LazyEntry& entry, std::uint32_t index) noexcept;

/// Looks up `name` (canonical UPPERCASE, case-insensitive) in the lazy
/// dispatch table. Returns the bound `LazyImpl` pointer on hit, or
/// `nullptr` when the name is not registered as a lazy form. Callers
/// invoke the returned pointer directly with the `Call` AST node + the
/// usual `Arena` / `FunctionRegistry` / `EvalContext` triple.
LazyImpl find_lazy_impl(std::string_view name) noexcept;

/// Stores the inclusive argument-count bounds of the lazy form `name` (the
/// meaning of `FunctionDef::min_arity` / `max_arity`, `kVariadic` for an
/// open list) and returns true, or returns false when `name` is not a lazy
/// form.
bool find_lazy_arity(std::string_view name, std::uint32_t* min_arity, std::uint32_t* max_arity) noexcept;

/// The canonical UPPERCASE spelling of the lazy form `name`, in static
/// storage, or an empty view when `name` is not a lazy form.
std::string_view find_lazy_canonical_name(std::string_view name) noexcept;

/// Returns a nullptr-terminated array of canonical UPPERCASE names in
/// the lazy dispatch table. Storage has static duration; callers must
/// not free the array. Used by `tree_walker.cpp::lazy_form_names`
/// (declared in `tree_walker.h`) to expose the routing decisions to
/// catalog/diagnostics consumers.
const char* const* lazy_table_names();

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_TREE_WALKER_LAZY_TABLE_H_
