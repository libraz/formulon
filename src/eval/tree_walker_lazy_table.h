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
#include "eval/param_set.h"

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
  // Value parameters over whose array argument the impl itself lifts the call. Dispatch reads it through
  // `lifts_array_at` (where pairing takes its array literal), spill_potential reads it, and a table drift test holds
  // the impls to it.
  ParamSet value_lifts = ParamSet::kNone;
  // Value parameters that pass the error elements of a computed array or of two or more elements into the call's
  // result unstamped, and read a one-element reference or scalar as a value.
  ParamSet pass_params = ParamSet::kNone;
  // Parameters under the former Analysis-ToolPak argument rule; the same field as `FunctionDef::atp_params`. The
  // dispatcher refuses a reference of more than one cell there with a plain #VALUE!; impls reading their own
  // arguments apply the boolean and omitted-slot rules through `eval_scalar_call_args`.
  ParamSet atp_params = ParamSet::kNone;
  // Single-value parameters where a reference of several cells meets an array literal in another such parameter.
  // The same field as `FunctionDef::paired_params`.
  ParamSet paired_params = ParamSet::kNone;
  // Range parameters where, when the call lifts, an array no reference produced answers the whole call with
  // `value_array_refusal` instead of joining each lifted call. Impls that lift their own criteria decide it themselves.
  ParamSet value_array_refused = ParamSet::kNone;
};

static_assert(sizeof(LazyEntry) == (sizeof(void*) == 8 ? 32 : 24), "LazyEntry must not grow");

/// Returns the row for `name` (canonical UPPERCASE, case-insensitive), or
/// nullptr when it is not a lazy form.
const LazyEntry* find_lazy_entry(std::string_view name) noexcept;

/// Whether a call of `entry` lifts over an array in argument `index` (0-based): every argument of a broadcasting form,
/// else a `lift_params` or `value_lifts` position. The same predicate as `lifts_array_at(const FunctionDef&, ...)`.
bool lifts_array_at(const LazyEntry& entry, std::uint32_t index) noexcept;

/// Whether an array in argument `index` (0-based), which `entry`'s impl maps itself, joins the dispatcher's lift once
/// a `lift_params` argument is an array, so the two broadcast together.
bool joins_lift(const LazyEntry& entry, std::uint32_t index) noexcept;

/// How the dispatcher answers the positions of a lifted call.
enum class LiftAnswer : std::uint8_t {
  kEach,            ///< Each position runs its own call.
  kFirstOnly,       ///< The first position and those given an error element run their call; the rest are blank.
  kFirstElseValue,  ///< As `kFirstOnly`, the rest #VALUE!.
};

/// The `LiftAnswer` of `entry`.
LiftAnswer lift_answer(const LazyEntry& entry) noexcept;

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
