//
// Workbook-level calculation settings: `CalcMode` mirrors Excel's
// `<calcPr calcMode="...">` attribute and `IterativeOptions` the "Enable
// iterative calculation" workbook option. They live outside `eval/` and
// `io/` so `Workbook`, the OOXML reader/writer, the recalc engine and the C
// ABI can all name them without including the full `workbook.h`.

#ifndef FORMULON_CALC_SETTINGS_H_
#define FORMULON_CALC_SETTINGS_H_

#include <cstddef>
#include <cstdint>

namespace formulon {

/// Excel calc-mode enum. Mirrors the `calcMode` attribute on `<calcPr>`
/// (`auto` / `manual` / `autoNoTable`).
///
/// `kAuto` computes pending cells before a value read or a save
/// (`Workbook::ensure_calculated()`); `kManual` leaves them pending until
/// `Workbook::recalc()`; `kAutoNoTable` is `kAuto` except that `recalc()`
/// skips What-If data tables, which `Workbook::recalc_data_tables()` then
/// computes on demand.
enum class CalcMode : std::uint8_t {
  kAuto = 0,
  kManual = 1,
  kAutoNoTable = 2,
};

/// Whether to schedule iterative cycles even when their cells are clean.
enum class CyclePass : std::uint8_t { kRun, kSkip };

/// Whether an incoming formula can close a circular reference.
enum class EditClosure : std::uint8_t { kCannot, kMay };

/// When an edit computes pending cells before applying its changes.
enum class EditSettle : std::uint8_t { kNever, kWhenCounting, kBeforeClosing };

/// Passes after applying an edit, optionally limited to edits that mark cells dirty.
struct EditPasses {
  std::uint8_t fixed;
  bool if_dirtied;
};

/// Cumulative counts for edit calculations and cycle-closure searches.
struct EditCalcCounters {
  std::uint64_t settles;
  std::uint64_t passes;
  std::uint64_t closure_visits;
};

/// Excel's default iteration cap when iterative calc is enabled.
constexpr std::uint32_t kDefaultMaxIterations = 100U;
/// Excel's own upper bound on the iteration count, as enforced by its
/// "Enable iterative calculation" dialog. Every path that populates
/// `IterativeOptions` from outside the engine clamps to this, because a
/// larger cap is not merely slow: the solver has no wall-clock limit and
/// no default cancellation hook, so a workbook asking for billions of
/// sweeps is an unrecoverable hang rather than a long calculation.
/// Clamping here matches the reference implementation instead of
/// trading fidelity for safety.
// @limit: excel
constexpr std::uint32_t kMaxIterationsCap = 32767U;
/// Maximum number of calculation features retained from a workbook.
// @limit: internal
constexpr std::size_t kMaxCalcFeatures = 64U;
/// Maximum length of a calculation feature name in UTF-8 bytes.
// @limit: internal
constexpr std::size_t kMaxCalcFeatureNameBytes = 256U;
/// Excel's default absolute convergence threshold.
constexpr double kDefaultMaxChange = 0.001;

/// Cell-reference style of the `<calcPr refMode>` attribute: the notation
/// the host UI shows formulas in.
enum class RefMode : std::uint8_t {
  kA1 = 0,
  kR1C1 = 1,
};

/// The `calcId` Excel 365 stamps on a save and a new workbook carries.
inline constexpr std::uint32_t kCurrentExcelCalcId = 191029U;

/// The `<calcPr>` attributes other than `calcMode` and the iterative trio.
/// Round-trip metadata the host UI mirrors; the engine itself evaluates the
/// same way whatever they hold. The defaults are the schema's; a new workbook
/// sets calcId in the Workbook factories, and a loaded workbook holds its
/// file's value.
struct CalcOptions {
  /// `fullPrecision`: false is "set precision as displayed".
  bool full_precision = true;
  bool calc_on_save = true;  ///< `calcOnSave`.
  RefMode ref_mode = RefMode::kA1;
  bool has_calc_id = false;     ///< `calcId` was present.
  std::uint32_t calc_id = 0;    ///< `calcId`: the calc engine version that last computed the file.
  bool concurrent_calc = true;  ///< `concurrentCalc`.
  bool has_concurrent_manual_count = false;
  std::uint32_t concurrent_manual_count = 0;  ///< `concurrentManualCount`.
  bool force_full_calc = false;               ///< `forceFullCalc`.
  bool full_calc_on_load = false;             ///< `fullCalcOnLoad`.
  bool calc_completed = true;                 ///< `calcCompleted`.

  /// Whether every attribute holds its schema default, i.e. nothing to write.
  bool is_default() const noexcept {
    return full_precision && calc_on_save && ref_mode == RefMode::kA1 && !has_calc_id && concurrent_calc &&
           !has_concurrent_manual_count && !force_full_calc && !full_calc_on_load && calc_completed;
  }
};

/// User-facing knobs governing iterative-calc behaviour. Mirrors Excel's
/// "Enable iterative calculation" workbook option. The defaults match
/// Excel: iterative calc disabled, capped at `kDefaultMaxIterations`
/// passes, `kDefaultMaxChange` absolute max-change threshold.
struct IterativeOptions {
  /// When false, circular components and cells that read their values keep
  /// their prior cached values (0 if none), including spills. When true, the
  /// recalc engine solves cyclic components with `run_iterative_solve`.
  bool enabled = false;
  /// Maximum number of evaluation passes the solver will run before
  /// giving up. Must be at least 1 to make any progress; the solver
  /// silently treats 0 as 1 to avoid an empty-loop edge case, and
  /// silently treats anything above `kMaxIterationsCap` as that cap.
  std::uint32_t max_iterations = kDefaultMaxIterations;
  /// Absolute convergence threshold. The solver stops as soon as
  /// `max(|v_n - v_{n-1}|) < max_change` across all numeric members. A
  /// non-positive value forces the solver to run for the full
  /// `max_iterations` since strict-less-than against any non-negative
  /// delta will never hold.
  double max_change = kDefaultMaxChange;
};

/// Clamps a file's iteration count into Excel's dialog range `[1, kMaxIterationsCap]`.
inline std::uint32_t clamp_iteration_count(long long count) noexcept {
  return count < 1                                           ? 1U
         : count > static_cast<long long>(kMaxIterationsCap) ? kMaxIterationsCap
                                                             : static_cast<std::uint32_t>(count);
}

/// Whether every calculation setting holds its default, i.e. no `<calcPr>` / `BrtCalcProp` is written.
inline bool calc_settings_are_default(CalcMode mode, const IterativeOptions& iter,
                                      const CalcOptions& options) noexcept {
  return mode == CalcMode::kAuto && !iter.enabled && iter.max_iterations == kDefaultMaxIterations &&
         iter.max_change == kDefaultMaxChange && options.is_default();
}

}  // namespace formulon

#endif  // FORMULON_CALC_SETTINGS_H_
