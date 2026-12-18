//
// The per-thread record of where the error a formula is producing came from.
// Excel saves a `#CALC!`, a `#SPILL!` and some `#VALUE!` / `#NAME?` results
// with a rich detail that depends on whether the formula made the error itself
// (and how) or received it from another cell. Producers note their origin on
// their error path only; a function that consumes an error forgets it; and the
// recalc commit reads what is left (see `evaluate_cell_for_recalc`). Reading a
// cell that caches a rich `#VALUE!` or `#NAME?` notes it as received; any
// other read notes nothing, so an empty slot at commit means a `#CALC!` or
// `#SPILL!` arrived from elsewhere.

#ifndef FORMULON_EVAL_ERROR_ORIGIN_H_
#define FORMULON_EVAL_ERROR_ORIGIN_H_

#include <cstdint>
#include <optional>

#include "sheet_metadata.h"

namespace formulon::parser {
class AstNode;
}  // namespace formulon::parser

namespace formulon::eval {

/// What the slot holds: nothing, a measured producer's detail, a producer
/// whose detail is not known, a spill refusal made at the evaluating anchor,
/// or a rich error read from another cell.
enum class ErrorOrigin : std::uint8_t { kNone, kMeasured, kUnknown, kRefusedHere, kReceived };

/// A producer whose rich detail is measured made an error.
void note_error_origin(CellErrorDetail detail) noexcept;

/// `note_error_origin` for a measured `#CALC!` with only a subType.
void note_calc_sub_type(std::uint32_t sub_type) noexcept;

/// A producer of `#CALC!` (or of a measured family's `#VALUE!`) whose detail
/// is not known made an error; the cell is saved with a plain error.
void note_unknown_error_origin() noexcept;

/// A cell caching a rich `code` error was read; `noted_error_detail()` is then
/// `code` propagated, with no stamp and no anchor.
void note_received_error(ErrorCode code) noexcept;

/// Records `node`, a reference or name just read, as where the received error
/// entered the formula.
void anchor_received_error(const parser::AstNode* node) noexcept;

/// Where the received error entered the formula; null when not anchored.
const parser::AstNode* received_error_anchor() noexcept;

/// A received `#VALUE!` passed binary operator `binop` (1 + parser::BinOp).
void stamp_received_operator(std::uint8_t binop) noexcept;

/// A received `#VALUE!` was read by a function, which took `iftab` (0 for
/// none) or, when nullopt, returned it as a plain error.
void stamp_received_function(std::optional<std::uint32_t> iftab) noexcept;

/// The evaluating anchor refused its own spill and recorded the footprint.
void note_spill_refused_here() noexcept;

/// An error-consuming function consumed an error, so no earlier origin
/// reaches the result through it.
void forget_error_origin() noexcept;

/// The slot's current state.
ErrorOrigin error_origin() noexcept;

/// The detail of the last measured or received note; meaningful while
/// `error_origin()` is `kMeasured` or `kReceived`.
CellErrorDetail noted_error_detail() noexcept;

/// The slot's state at one moment, for the left error operand to win.
struct ErrorOriginSnapshot {
  ErrorOrigin origin = ErrorOrigin::kNone;
  CellErrorDetail detail;
  const parser::AstNode* anchor = nullptr;
};

/// The slot as it stands; taken when the first error operand is produced.
ErrorOriginSnapshot snapshot_error_origin() noexcept;

/// Puts back `snapshot` once that first error operand becomes the result.
void restore_error_origin(const ErrorOriginSnapshot& snapshot) noexcept;

/// Adds `detail` to this thread's error-origin table and returns its handle
/// for `Value::error(code, handle)`; 0 when no `ErrorOriginScope` is open.
std::uint32_t mint_error_handle(CellErrorDetail detail) noexcept;

/// The detail behind `handle`; nullopt for 0 or a handle not in the table.
std::optional<CellErrorDetail> error_handle_detail(std::uint32_t handle) noexcept;

/// Whether the table holds any entry; when false no value carries a handle.
bool error_handles_minted() noexcept;

/// How many handles this thread has minted; with `error_handle_strips()`, the
/// table's work count.
std::uint64_t error_handle_mints() noexcept;

/// Resets `error_handle_mints()` to 0.
void reset_error_handle_mints() noexcept;

/// Bounds one evaluation that owns its result's origin: empties the slot on
/// entry and restores the enclosing evaluation's on exit. The outermost scope
/// owns the error-origin table and empties it on exit, ending every handle.
class ErrorOriginScope {
 public:
  ErrorOriginScope() noexcept;
  ~ErrorOriginScope() noexcept;

  ErrorOriginScope(const ErrorOriginScope&) = delete;
  ErrorOriginScope& operator=(const ErrorOriginScope&) = delete;
  ErrorOriginScope(ErrorOriginScope&&) = delete;
  ErrorOriginScope& operator=(ErrorOriginScope&&) = delete;

 private:
  ErrorOriginSnapshot saved_;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_ERROR_ORIGIN_H_
