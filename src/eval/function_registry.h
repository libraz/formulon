//
// Function dispatch table for the Formulon calc engine.
//
// `FunctionRegistry` is a case-insensitive lookup keyed by canonical
// UPPERCASE name. Every Formulon built-in (and every host-registered
// extension) is described by a `FunctionDef`. The evaluator pre-evaluates
// each argument and short-circuits on the left-most error before invoking
// the entry's `impl`; the callee remains responsible for any per-argument
// coercion via the helpers in `eval/coerce.h`.

#ifndef FORMULON_EVAL_FUNCTION_REGISTRY_H_
#define FORMULON_EVAL_FUNCTION_REGISTRY_H_

#include <cstddef>
#include <cstdint>
#include <limits>
#include <memory>
#include <string_view>

#include "eval/group_element.h"
#include "eval/param_set.h"
#include "excel_profile.h"
#include "utils/arena.h"
#include "utils/cancellation_snap.h"
#include "value.h"

namespace formulon {
namespace eval {

/// Sentinel for `FunctionDef::max_arity` denoting an unbounded variadic.
inline constexpr std::uint32_t kVariadic = std::numeric_limits<std::uint32_t>::max();

/// How a function reads an argument that is a grid of references (an array
/// whose elements are references).
enum class GridArg : std::uint8_t {
  kElementError,   ///< Each element dereferences as a value operand does: #VALUE!.
  kPerRef,         ///< The call runs once per element, the element passed as a reference.
  kPerValue,       ///< Elements read as values: a one-cell element gives its value, a larger one #VALUE!.
  kTopLeft,        ///< Elements read as their top-left cells, through the range-sourced filters.
  kOpaque,         ///< Elements are opaque blanks; error elements keep their error.
  kKeepRef,        ///< The grid is passed on unchanged; a one-element argument is read as a value.
  kReshape,        ///< The function rearranges elements; the result keeps them as references.
  kReshapeValue,   ///< As `kReshape`, but a one-element argument is read as a value.
  kLambdaElement,  ///< Each element binds to the lambda parameter as a reference.
  kWholeValue,     ///< The whole call is #VALUE!.
  kWholeNA,        ///< The whole call is #N/A.
};

/// Whether `cls` rearranges a grid's elements into its result (`kReshape`, `kReshapeValue`).
constexpr bool reshapes(GridArg cls) noexcept {
  return cls == GridArg::kReshape || cls == GridArg::kReshapeValue;
}

/// Running state of a reducer taken one value at a time (`FoldOps`).
struct FoldState {
  FinalStepSnapSum sum;  ///< Running sum, snapped on its last addition.
  double total = 0.0;    ///< Running product or extreme.
  double count = 0.0;    ///< Values taken.
  bool any = false;      ///< Whether `total` holds a value yet.
};

/// A range-aware reducer expressed one value at a time, so the dispatcher can
/// stream a whole-axis argument's repeated tail through it without building
/// the array. The function's `impl` folds its argument list through the same
/// steps, so both paths compute identically.
struct FoldOps {
  /// Takes one (already filtered) argument value. Returns false with `*err`
  /// set to end the reduction with that error.
  bool (*step)(FoldState& state, const Value& value, Value* err);
  /// The reduction's result once every value has been taken.
  Value (*finish)(const FoldState& state);
};

/// The value a syntactically omitted argument slot (`F(a,,c)`) takes in
/// place of blank coercion. A blank-cell reference in the slot still coerces
/// as blank (0 / FALSE / "").
struct OmittedArgDefault {
  enum class Kind : std::uint8_t {
    kNumber,  ///< `number`.
    kBool,    ///< `number != 0`.
    kAbsent,  ///< Not supplied: a trailing run of such omitted slots is dropped from the call.
  };
  std::uint32_t slot;
  Kind kind;
  double number;
};

/// Built-in function entry. Every Formulon function (and every host-registered
/// extension) is described by a `FunctionDef` and looked up by its canonical
/// UPPERCASE name.
struct FunctionDef {
  /// Result-shape policy used by dependency/partial-recalc analysis. Scalar
  /// functions collapse their inputs; Broadcast functions preserve an array
  /// input's shape; Array functions originate an array independently of
  /// their inputs; Reduce functions are explicit scalar aggregators. A host
  /// extension that does not opt into a policy remains conservatively
  /// array-capable so a custom dynamic-array UDF is not missed by partial
  /// closure discovery.
  enum class ResultShape : std::uint8_t {
    kScalar = 0,
    kBroadcast = 1,
    kArray = 2,
    kReduce = 3,
    /// Internal BuiltinRegistration sentinel. Host FunctionDef values should
    /// use one of the four concrete policies above.
    kAuto = 4,
  };

  /// Canonical UPPERCASE name (e.g. `"SUM"`). Must be ASCII.
  std::string_view canonical_name;
  /// Inclusive minimum number of arguments accepted.
  std::uint32_t min_arity;
  /// Inclusive maximum number of arguments. Use `kVariadic` for unlimited.
  std::uint32_t max_arity;
  /// Implementation. The dispatcher pre-evaluates every argument; the callee
  /// coerces each one in its check order, an error argument coercing to its
  /// own error.
  Value (*impl)(const Value* args, std::uint32_t arity, Arena& arena);
  /// When true (the default, matching Excel for the vast majority of
  /// functions), the call reports its first failing argument: a scalar
  /// function's impl receives error arguments in their slots and fails on the
  /// first one it coerces, and an error argument it does not read still wins
  /// over a non-error result. A range-aware function that reads its range cells
  /// unfiltered does the same with those cells in argument order (see
  /// `reads_range_errors_in_order`); one with a single-value last slot reports
  /// the error cells of its array after that value (see
  /// `defers_range_cell_errors`); any other one short-circuits on the
  /// left-most error argument. When false, errors are ordinary arguments -
  /// required by the IS* type-predicate family (`ISERROR`, `ISERR`, `ISNA`,
  /// `ISNUMBER`, `ISTEXT`, `ISBLANK`, `ISLOGICAL`).
  bool propagate_errors = true;

  /// When true, the dispatcher in `tree_walker` expands any argument whose
  /// AST is `NodeKind::RangeOp` by walking the referenced rectangle on the
  /// bound sheet and flattening the cell values (row-major) into the args
  /// vector. When false, a RangeOp argument evaluates to `#VALUE!` as
  /// before. Only simple literal ranges (Ref:Ref) are expanded; any other
  /// RangeOp shape (e.g. INDIRECT-produced) surfaces as `#REF!`.
  bool accepts_ranges = false;

  /// Provenance-aware filter: when set, only Number-typed values flowing in
  /// through a RangeOp (or range-like) argument survive flattening; Bool,
  /// Text, and Blank cells inside the range are dropped before reaching the
  /// impl. Direct scalar arguments are unaffected and continue to coerce
  /// through the normal rules. Mirrors Excel's behaviour for SUM / AVERAGE /
  /// MIN / MAX / PRODUCT, where a bool cell sourced from a range is skipped
  /// silently while a bool passed directly coerces to 1 / 0.
  bool range_filter_numeric_only = false;

  /// Provenance-aware filter for AND / OR: when set, Number and Bool values
  /// flowing in through a RangeOp argument survive (numbers coerce to bool
  /// via 0 / non-zero), and Text / Blank cells inside the range are
  /// dropped silently. Direct scalar arguments still flow through the
  /// dispatcher's normal coercion, so a text literal passed directly
  /// surfaces as #VALUE!.
  bool range_filter_bool_coercible = false;

  /// Provenance-aware transform for the "A" family
  /// (AVERAGEA / MAXA / MINA / VARA / VARPA / STDEVA / STDEVPA): when set,
  /// range-sourced cells are coerced to numbers before reaching the impl --
  /// Bool becomes 0 / 1, Text (including the empty string) becomes 0, Blank
  /// cells are dropped, and Number cells are kept unchanged. Direct scalar
  /// arguments pass through unchanged (so a direct TRUE still coerces to 1
  /// via the impl's own `coerce_to_number`, and a direct non-numeric text
  /// still surfaces `#VALUE!`).
  bool range_filter_a_coerce = false;

  /// Mac-aligned policy for arguments that resolve to `Value::blank()`.
  /// Only applies to scalar (non-range, non-array-literal, non-OFFSET-call)
  /// arg slots; cells inside an expanded RangeOp or `OFFSET(...)` call are
  /// always coerced to 0 regardless of this setting (matching Excel's
  /// "blank in a range = 0" rule for SUM/AVERAGE/GCD-range/etc.).
  ///
  ///   * `Allow` (default) - Blank coerces to 0 via `coerce_to_number`.
  ///   * `RejectAllScalarsBlank` - Blank scalar `Ref` slots, and references
  ///     that read one blank cell, are omitted from the callee's arguments. If every scalar argument is such a blank,
  ///     `blank_scalar_error` is surfaced. Used by `GCD` / `LCM` /
  ///     `MULTINOMIAL`, where Mac surfaces `#VALUE!` for `=GCD(A1,B1,C1)`
  ///     (all blank refs) but returns `0` for `=GCD(A1:C1)` (range form,
  ///     same blank cells).
  ///     `atp_params` decides an omitted slot first.
  ///   * `RejectAnyScalarBlank` - Any blank scalar `Ref` slot surfaces
  ///     `blank_scalar_error`. Used by `MODE` / `MODE.SNGL` / `MODE.MULT`,
  ///     where Mac returns `#VALUE!` for `=MODE(B2,2,2)` with B2 blank but
  ///     skips the same cell in `=MODE(B2:B3,2,2)`.
  enum class BlankScalarPolicy : std::uint8_t {
    Allow = 0,
    RejectAllScalarsBlank = 1,
    RejectAnyScalarBlank = 2,
  };
  BlankScalarPolicy blank_scalar_policy = BlankScalarPolicy::Allow;
  /// Error code surfaced when `blank_scalar_policy` fires. Ignored when
  /// the policy is `Allow`. Defaults to `Value` purely so the field has a
  /// well-defined value; consumers must set this together with the policy.
  ErrorCode blank_scalar_error = ErrorCode::Value;

  /// Appended after the historical fields so aggregate initialization by
  /// host code remains source-compatible. Custom FunctionDef values default
  /// to the conservative array-capable policy.
  ResultShape result_shape = ResultShape::kArray;

  /// Parameters under the former Analysis-ToolPak argument rule (QUOTIENT, MROUND, the engineering and bond
  /// families, ...): a scalar argument that evaluates to a boolean is `#VALUE!`, an omitted required slot (below
  /// `min_arity`, or any slot of a variadic) is `#N/A`, trailing omitted optional slots are dropped so the impl
  /// applies its defaults, and a reference of more than one cell in a single-value slot is `#VALUE!`. A blank-cell
  /// reference still coerces to 0. The same field as `LazyEntry::atp_params`.
  ParamSet atp_params = ParamSet::kNone;
  /// With `atp_params`, an omitted optional slot is `#N/A` too
  /// instead of taking its default (ERF's `upper_limit`: `ERF(0.5,)`).
  bool atp_omitted_optional_is_na = false;
  /// For a range-aware function whose last argument is a single value (the
  /// `k` of LARGE / PERCENTILE / TRIMMEAN): that argument bypasses the range
  /// filters and coerces as a direct argument, and an array or multi-cell
  /// range there evaluates the function once per element.
  bool last_arg_scalar = false;
  /// For a range-aware function whose first argument is a single value (the
  /// rate of NPV, the principal of FVSCHEDULE): the `last_arg_scalar` rule
  /// applied to that argument.
  bool first_arg_scalar = false;
  /// Mac Excel does not provide the function, so on a Mac profile the name
  /// is unknown: the call is `#NAME?` before arity or arguments are checked,
  /// whatever the arguments evaluate to.
  bool absent_on_mac = false;
  /// The function checks its arguments last to first: when two arguments
  /// fail, the later one's failure is reported (DELTA, GESTEP, RANDBETWEEN,
  /// VALUETOTEXT and the base conversions taking a places argument). Every
  /// other function reports the first failing argument in argument order.
  bool checks_args_last_first = false;
  /// How the function reads a grid-of-references argument. See `GridArg`.
  GridArg grid_arg = GridArg::kElementError;
  /// One-value-at-a-time form of a range-aware reducer, or null. See `FoldOps`.
  const FoldOps* fold = nullptr;
  /// Defaults of omitted argument slots, `omitted_default_count` entries, or
  /// null. A slot without an entry is passed as blank. See `OmittedArgDefault`.
  const OmittedArgDefault* omitted_defaults = nullptr;
  std::uint32_t omitted_default_count = 0;
  /// Parameters that pass the error elements of an array read through them (a computed array, a spill or a
  /// reference of two or more cells) into the result unstamped, and read a one-cell reference or scalar as a
  /// value. The eager twin of `LazyEntry::pass_params`.
  ParamSet pass_params = ParamSet::kNone;
  /// Single-value parameters where a reference of several cells meets an array literal in another such parameter.
  /// The same field as `LazyEntry::paired_params`.
  ParamSet paired_params = ParamSet::kNone;
  /// How a GROUPBY / PIVOTBY group cell among an array argument's values is read.
  NestedElement nested_element = NestedElement::kAsValueError;
  /// An array in the first argument alone gives the result its shape; every later array argument then gives its
  /// top-left value (HYPERLINK).
  bool first_arg_shapes = false;
};

// The tail after `first_arg_shapes` has no spare byte.
static_assert(sizeof(FunctionDef) == (sizeof(void*) == 8 ? 72 : 52), "FunctionDef must not grow");

/// Whether a call of `def` lifts over an array in argument `index` (0-based): every argument of a broadcasting
/// function. The same predicate as `lifts_array_at(const LazyEntry&, ...)`.
constexpr bool lifts_array_at(const FunctionDef& def, std::uint32_t /*index*/) noexcept {
  return def.result_shape == FunctionDef::ResultShape::kBroadcast;
}

/// A range-aware function that reads every value as given - no range filter
/// and no single-value slot (GCD, LCM, MULTINOMIAL, IMSUM, IMPRODUCT, CONCAT):
/// its range cells, error cells included, reach the impl in argument order and
/// the first value that fails is the result.
inline bool reads_range_errors_in_order(const FunctionDef& def) {
  return def.propagate_errors && def.accepts_ranges && !def.range_filter_numeric_only &&
         !def.range_filter_bool_coercible && !def.range_filter_a_coerce && !def.last_arg_scalar &&
         !def.first_arg_scalar;
}

/// A range-aware function taking an array beside a single-value last slot
/// (LARGE, SMALL, PERCENTILE, QUARTILE, TRIMMEAN): an error held in a cell or
/// an element of the array is reported only once that value has coerced. An
/// error the array slot itself evaluates to keeps its place in argument order.
inline bool defers_range_cell_errors(const FunctionDef& def) {
  return def.propagate_errors && def.accepts_ranges && def.last_arg_scalar;
}

/// Case-insensitive function lookup table. Registry keys are stored in an
/// owned UPPERCASE form internally; lookup folds ASCII bytes while hashing and
/// comparing without allocating. FunctionDef::canonical_name remains the
/// caller-supplied view. Insertion order is not preserved.
class FunctionRegistry {
 public:
  FunctionRegistry();
  ~FunctionRegistry();

  FunctionRegistry(const FunctionRegistry&) = delete;
  FunctionRegistry& operator=(const FunctionRegistry&) = delete;
  FunctionRegistry(FunctionRegistry&&) noexcept;
  FunctionRegistry& operator=(FunctionRegistry&&) noexcept;

  /// Registers `def` keyed by its canonical name. Returns false if a function
  /// with the same name was already registered (no overwrite).
  bool register_function(const FunctionDef& def);

  /// Returns a pointer to the registered definition for `name`, or nullptr if
  /// no such function exists. ASCII letters in `name` are folded for lookup;
  /// non-ASCII bytes are compared verbatim.
  const FunctionDef* lookup(std::string_view name) const noexcept;

  /// Returns the number of registered functions.
  std::size_t size() const noexcept;

  /// Invokes `cb(name, ctx)` once for each registered function, where `name`
  /// is the canonical UPPERCASE key under which the entry was stored. Order
  /// is unspecified; callbacks must not mutate the registry. Exposed
  /// primarily for drift-detection tooling (see
  /// `tests/unit/registry_catalog_test.cpp` and `tools/catalog/status.py`).
  void for_each_name(void (*cb)(std::string_view name, void* ctx), void* ctx) const;

 private:
  // PIMPL keeps the hash table and owned keys out of this public header.
  struct Impl;
  std::unique_ptr<Impl> impl_;
};

/// Returns the process-wide default registry, populated with all Formulon
/// built-ins. Thread-safe lazy initialization (Meyers singleton). The returned
/// reference has program lifetime; callers must not free or mutate it.
const FunctionRegistry& default_registry();

/// Whether `host` provides the function `def` defines (`FunctionDef::absent_on_mac`).
bool present_on_host(const FunctionDef& def, ExcelHost host) noexcept;

/// Returns the definition `name` calls under the current evaluation profile:
/// `registry.lookup(name)`, or nullptr when the function is absent on the
/// profile's host (`FunctionDef::absent_on_mac`), so that the name behaves as
/// an unknown name wherever it would call or denote a built-in.
const FunctionDef* lookup_on_current_host(const FunctionRegistry& registry, std::string_view name) noexcept;

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_FUNCTION_REGISTRY_H_
