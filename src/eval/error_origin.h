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

#include <cstddef>
#include <cstdint>
#include <optional>

#include "sheet_metadata.h"
#include "value.h"

namespace formulon::parser {
class AstNode;
}  // namespace formulon::parser

namespace formulon::eval {

/// What the slot holds: nothing, a measured producer's detail, a producer
/// whose detail is not known, a range with too many cells for one read, a
/// spill refusal made at the evaluating anchor, or a rich error read from
/// another cell.
enum class ErrorOrigin : std::uint8_t { kNone, kMeasured, kUnknown, kRefusedRead, kRefusedHere, kReceived };

/// A producer whose rich detail is measured made an error.
void note_error_origin(CellErrorDetail detail) noexcept;

/// `note_error_origin` for a measured `#CALC!` with only a subType.
void note_calc_sub_type(std::uint32_t sub_type) noexcept;

/// A producer of `#CALC!` (or of a measured family's `#VALUE!`) whose detail
/// is not known made an error; the cell is saved with a plain error.
void note_unknown_error_origin() noexcept;

/// A range was not read because it has too many cells; the cell is saved with
/// a plain `#CALC!`.
void note_refused_read() noexcept;

/// Whether `value` is the `#CALC!` of the refused read last noted. A function
/// that takes errors as values fails on it: it stands for cells not read.
bool is_refused_read(const Value& value) noexcept;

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

/// The detail error `value` is saved with: the received one its handle
/// carries, else the measured origin noted for its code; nullopt for a plain
/// error or any other value.
std::optional<CellErrorDetail> carried_error_detail(const Value& value) noexcept;

/// Whether the table holds any entry; when false no value carries a handle.
bool error_handles_minted() noexcept;

/// The table's size: handles minted after this mark are above it.
std::uint32_t error_handle_mark() noexcept;

/// Records `node` as where each handle minted since `mark` entered the
/// formula: every one for a reference or name just read (the outermost read
/// wins), only those not yet entered for an argument read in bulk.
void enter_error_handles(std::uint32_t mark, const parser::AstNode* node, bool overwrite) noexcept;

/// Where `handle`'s error entered the formula; null when not entered.
const parser::AstNode* error_handle_entry(std::uint32_t handle) noexcept;

/// Records `arg` as the argument that read each handle minted since `mark` in
/// bulk, as an array element; the innermost such argument is replaced by the next.
void note_bulk_read_handles(std::uint32_t mark, const parser::AstNode* arg) noexcept;

/// The argument that last read `handle` in bulk; null when none did.
const parser::AstNode* error_handle_bulk_arg(std::uint32_t handle) noexcept;

/// Records that `arg` read `elements` values: each handle minted since `mark` that entered nowhere yet enters
/// at `arg`, and, when it read two or more, `arg` becomes the argument that read them among several (a later
/// such read replaces it).
void note_argument_read(std::uint32_t mark, const parser::AstNode* arg, std::size_t elements) noexcept;

/// The argument that last read `handle` among two or more elements; null when none did.
const parser::AstNode* error_handle_many_arg(std::uint32_t handle) noexcept;

/// Records `arg` as the argument each handle minted since `mark` came out of;
/// an enclosing argument evaluated later replaces it.
void note_argument_handles(std::uint32_t mark, const parser::AstNode* arg) noexcept;

/// The argument `handle`'s error last came out of; null when none was noted.
const parser::AstNode* error_handle_through_arg(std::uint32_t handle) noexcept;

/// Whether an operator or function stamped `handle`'s error after it last
/// entered the formula.
bool error_handle_stamped(std::uint32_t handle) noexcept;

/// `value` entering the formula afresh at `node` (a name whose bound value is
/// an error): a new handle with the same detail.
Value reenter_error(const Value& value, const parser::AstNode* node);

/// `value` with a received `#VALUE!` stamped by binary operator `binop`
/// (1 + parser::BinOp), the stamp nearest the read kept; any other value as is.
Value stamp_error_operator(const Value& value, std::uint8_t binop);

/// `value` with a received `#VALUE!` read by a function that takes `iftab` (0
/// for none), or plain when nullopt; any other value as is.
Value stamp_error_function(const Value& value, std::optional<std::uint32_t> iftab);

/// Whether `value` carries a received `#VALUE!` a stamp may still change.
bool carries_stampable_error(const Value& value) noexcept;

/// How many handles this thread has minted; with `error_handle_strips()`, the
/// table's work count.
std::uint64_t error_handle_mints() noexcept;

/// Resets `error_handle_mints()` to 0.
void reset_error_handle_mints() noexcept;

/// Notes `count` array elements scanned for a stampable error.
void note_error_stamp_scan(std::size_t count) noexcept;

/// How many array elements this thread has scanned for a stampable error.
std::uint64_t error_stamp_scans() noexcept;

/// Resets `error_stamp_scans()` to 0.
void reset_error_stamp_scans() noexcept;

/// How many handles this thread has noted as coming out of an argument.
std::uint64_t error_through_arg_writes() noexcept;

/// Resets `error_through_arg_writes()` to 0.
void reset_error_through_arg_writes() noexcept;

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
