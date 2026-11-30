//
// One invocation of a host-registered function: the callback types, the
// shaped arguments a callback reads, the result it sets, and the argument
// broadcast that turns evaluated arguments into a cell result.
//
// Arguments borrow the evaluation arena and are valid only while the callback
// runs. A result is deep-copied by its setter, so a callback may set it from
// temporary storage; `call_host_function` copies it into the arena before the
// `HostCall` goes away. Every callback runs inside `detail::HostCallbackScope`,
// so recalc and registration from a callback are refused as re-entrant.

#ifndef FORMULON_EVAL_HOST_CALL_H_
#define FORMULON_EVAL_HOST_CALL_H_

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/tail_array.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {

class Arena;
class PictureTable;
class Sheet;

namespace eval {

struct HostFunctionSpec;
struct HostFunctionEntry;
class HostTokenStore;
class HostCall;
struct ArrayView;
enum class HostFunctionMode : std::int32_t;

/// What a host function callback reports.
enum class HostCallOutcome : std::uint8_t { kOk, kFailed };

/// A host function's callback. It reads the arguments of `call` and sets its
/// result; returning `kFailed`, or `kOk` without a result, makes the call
/// `#VALUE!`.
using HostFunctionCallback = HostCallOutcome (*)(HostCall& call, void* user_data);

/// Releases a host function's `user_data`.
using HostUserDataFree = void (*)(void* user_data);

/// Kind of one argument as a callback sees it.
enum class HostArgKind : std::uint8_t {
  kValue,      ///< One value, 1x1.
  kArray,      ///< `rows` x `cols` values, row-major.
  kReference,  ///< A list of areas.
  kOmitted,    ///< An empty slot, or a parameter past the last argument; 0x0.
};

/// One area of a reference argument.
struct HostArea {
  std::uint32_t sheet_index = 0;
  std::string_view sheet_name;
  /// Inclusive rectangle the reference names; a whole column / row spans the grid.
  std::uint32_t row_first = 0;
  std::uint32_t col_first = 0;
  std::uint32_t row_last = 0;
  std::uint32_t col_last = 0;
  /// The values read, row-major: the whole rectangle, or for a whole column /
  /// row only its populated head (`value_rows` x `value_cols`).
  std::uint32_t value_rows = 0;
  std::uint32_t value_cols = 0;
  const Value* values = nullptr;
};

/// One argument of a call.
struct HostArg {
  HostArgKind kind = HostArgKind::kOmitted;
  /// `kValue` 1x1, `kArray` its shape, `kReference` and `kOmitted` 0x0.
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  /// `rows * cols` values, row-major.
  const Value* values = nullptr;
  /// `kReference` only.
  const HostArea* areas = nullptr;
  std::uint32_t area_count = 0;
};

/// The formula cell a call evaluates for.
struct HostCaller {
  std::uint32_t sheet_index = 0;
  std::uint32_t row = 0;
  std::uint32_t col = 0;
};

/// Most elements a result array may hold, so that it stays allocatable on wasm32.
// @limit: engine
inline constexpr std::uint64_t kMaxHostResultElements = 1ULL << 24U;

/// Checks the grid and element-count limits shared by setters and posts.
Expected<void, Error> check_host_result_shape(std::uint32_t rows, std::uint32_t cols);

/// Checks a result element without consulting the workbook's picture table.
Expected<void, Error> check_host_result_element(const Value& value);

/// The arguments, caller and result of one callback invocation.
/// Neither copyable nor movable: result text views point into its own storage.
class HostCall {
 public:
  /// `args` (`arg_count` entries) must outlive the call. `pictures` is the
  /// workbook's picture table a picture result is checked against; null
  /// refuses every picture. The extended constructor also enables token
  /// creation for the claimed async call.
  HostCall(const HostArg* args, std::uint32_t arg_count, std::optional<HostCaller> caller,
           const PictureTable* pictures) noexcept;
  HostCall(const HostArg* args, std::uint32_t arg_count, std::optional<HostCaller> caller, const PictureTable* pictures,
           HostTokenStore* tokens, std::uint64_t seq, HostFunctionMode mode) noexcept;

  HostCall(const HostCall&) = delete;
  HostCall& operator=(const HostCall&) = delete;
  HostCall(HostCall&&) = delete;
  HostCall& operator=(HostCall&&) = delete;

  std::uint32_t arg_count() const noexcept { return arg_count_; }

  /// Precondition: `index < arg_count()`.
  const HostArg& arg(std::uint32_t index) const noexcept { return args_[index]; }

  /// The calling formula cell, absent outside a cell formula.
  const std::optional<HostCaller>& caller() const noexcept { return caller_; }

  /// Refuses a `rows` x `cols` result before its values are built: with
  /// `kPreconditionFailed` when a result is already set, then
  /// `kInvalidArgument` for more than `a1::kMaxRows` rows or `a1::kMaxCols`
  /// columns, then `kSecurityResourceLimit` for more than
  /// `kMaxHostResultElements` elements. Both setters run it first.
  Expected<void, Error> check_result_shape(std::uint32_t rows, std::uint32_t cols) const;

  /// Sets a scalar result. Fails as `check_result_shape(1, 1)`, then with
  ///   * `kInvalidArgument` for a NaN or infinite number, text over
  ///     `kExcelTextCapUnits` UTF-16 units, an unknown error code, a picture
  ///     id the workbook does not hold, or an array, reference or LAMBDA.
  /// A negative zero is stored as zero. On failure nothing is stored.
  Expected<void, Error> set_result_value(const Value& value);

  /// Sets a `rows` x `cols` result from `values`, row-major (non-null unless
  /// the shape is empty). Fails as `check_result_shape`, then as
  /// `set_result_value` for any element. An empty shape is
  /// accepted; the call's value is then `#CALC!`.
  Expected<void, Error> set_result_array(std::uint32_t rows, std::uint32_t cols, const Value* values);

  /// Creates a token for an asynchronous or streaming call. A second token,
  /// a token after setting a result, and a token in synchronous mode fail.
  Expected<std::uint64_t, Error> create_token();

  /// Records a diagnostic for a failed call, replacing any earlier one.
  void set_error_message(std::string_view message) { error_message_ = std::string(message); }

  bool has_result() const noexcept { return state_ == State::kResultSet; }
  bool has_token() const noexcept { return state_ == State::kTokenCreated; }
  bool result_is_array() const noexcept { return result_is_array_; }
  std::uint32_t result_rows() const noexcept { return result_rows_; }
  std::uint32_t result_cols() const noexcept { return result_cols_; }
  /// `result_rows() * result_cols()` values, row-major; one value for a scalar.
  /// Text views stay valid while this call is alive.
  const std::vector<Value>& result_cells() const noexcept { return result_cells_; }
  const std::string& error_message() const noexcept { return error_message_; }

 private:
  // Refuses an element `set_result_value` would refuse.
  Expected<void, Error> check_element(const Value& value) const;
  // The stored form of a checked element; text is appended to `result_text_`.
  Value store_element(const Value& value);

  const HostArg* args_;
  std::uint32_t arg_count_;
  std::optional<HostCaller> caller_;
  const PictureTable* pictures_;
  enum class State : std::uint8_t { kNone, kResultSet, kTokenCreated };
  State state_ = State::kNone;
  HostTokenStore* tokens_ = nullptr;
  std::uint64_t seq_ = 0;
  HostFunctionMode mode_;
  bool result_is_array_ = false;
  std::uint32_t result_rows_ = 0;
  std::uint32_t result_cols_ = 0;
  std::vector<Value> result_cells_;
  std::string result_text_;
  std::string error_message_;
};

/// Marks the evaluation a host function call happens under. The data-table
/// substitution path opens one with `substitution = true`.
class HostEvalScope {
 public:
  explicit HostEvalScope(bool substitution) noexcept;
  HostEvalScope(const Sheet& sheet, std::uint32_t row, std::uint32_t col) noexcept;
  ~HostEvalScope();
  HostEvalScope(const HostEvalScope&) = delete;
  HostEvalScope& operator=(const HostEvalScope&) = delete;
  HostEvalScope(HostEvalScope&&) = delete;
  HostEvalScope& operator=(HostEvalScope&&) = delete;

  bool substitution() const noexcept { return substitution_; }
  bool owns_cell() const noexcept { return sheet_ != nullptr; }
  bool owns_cell(const Sheet* sheet, std::uint32_t row, std::uint32_t col) const noexcept {
    return owns_cell() && sheet_ == sheet && row_ == row && col_ == col;
  }
  void touch(std::uint64_t seq) const;
  /// Returns the touched sequence numbers in ascending order, with duplicates removed.
  std::vector<std::uint64_t> take_touches() noexcept;

  /// The innermost scope open on this thread, or null.
  static const HostEvalScope* current() noexcept;

 private:
  bool substitution_;
  const Sheet* sheet_ = nullptr;
  std::uint32_t row_ = 0;
  std::uint32_t col_ = 0;
  mutable std::vector<std::uint64_t> touches_;
  const HostEvalScope* prev_;
};

/// How one argument evaluated, before it is shaped for the callback.
enum class HostInputKind : std::uint8_t {
  kOmitted,    ///< An empty argument slot.
  kValue,      ///< `value`: a scalar, an array, or a whole column / row.
  kReference,  ///< `areas`: a REFERENCE parameter's reference in this workbook.
  kMultiArea,  ///< A reference of several areas given where a value is read.
};

/// One evaluated argument.
struct HostInput {
  HostInputKind kind = HostInputKind::kOmitted;
  /// `kValue`: a `TailArray` stands for a whole column / row.
  Shaped value;
  /// `kReference`: `area_count` areas, valid for the call.
  const HostArea* areas = nullptr;
  std::uint32_t area_count = 0;
};

/// The value of one host function call and what its callbacks reported.
struct HostCallResult {
  Value value = Value::blank();
  /// Callback invocations made.
  std::uint32_t calls = 0;
  /// Invocations that failed or set no result.
  std::uint32_t failures = 0;
  /// The diagnostic of the first failure, empty when it gave none.
  std::string first_failure_message;
};

/// The row-major values of an ARRAY / VALUE argument; a whole column / row is its populated head.
/// A scalar's view points at `shaped.value`.
ArrayView shaped_view(const Shaped& shaped);

/// Calls `spec`'s callback over `inputs` (`input_count` arguments, which
/// `spec.accepts_arg_count` admits) and returns the cell value, its text and
/// arrays in `arena`.
///
/// Parameters past `input_count` are passed as omitted. A VALUE parameter
/// given an array, or the populated head of a whole column / row, is called
/// once per element: the lifted shapes combine as built-in broadcasting does
/// (a 1-row / 1-column operand stretches, any other shortfall is `#N/A` for
/// that element), each element takes the top-left of an array result, and
/// the result is an array. A whole column / row never stretches along its own
/// axis: beside a longer operand it supplies its tail (blank) past the head.
/// ARRAY and REFERENCE arguments are passed whole on every call; an ARRAY
/// argument whose populated head is empty is passed as one blank. Nothing is
/// called when an argument, taken in order, is a REFERENCE parameter given an
/// error value (the value is that error) or a non-reference, a VALUE / ARRAY
/// parameter given several areas, or a LAMBDA (the value is `#VALUE!`). Other
/// error values are passed to the callback as they are. A failed call, or one
/// that sets no result, is `#VALUE!`; an empty array result is `#CALC!`, as is
/// a call whose every lifted VALUE argument has an empty populated head.
HostCallResult call_host_function(const HostFunctionSpec& spec, const HostInput* inputs, std::uint32_t input_count,
                                  const std::optional<HostCaller>& caller, const PictureTable* pictures, Arena& arena);

/// Calls a registered entry, using the token store for ASYNC and STREAM modes.
/// Only a stored formula cell scope may claim a new key; other contexts only
/// look up an existing key and otherwise return `#BUSY!`.
HostCallResult call_host_function(const HostFunctionEntry& entry, bool date1904, const HostInput* inputs,
                                  std::uint32_t input_count, const std::optional<HostCaller>& caller,
                                  const PictureTable* pictures, HostTokenStore& tokens, bool allow_claim, Arena& arena);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_HOST_CALL_H_
