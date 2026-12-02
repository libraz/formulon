//
// Host-registered functions: the registration record a host supplies and the
// per-workbook table that owns the registered entries.
//
// A host function is named as a defined name is, and identified by the key
// defined names resolve and collide under (`sheet_name.h`): case, width and
// kana type fold, NFC equals NFD, accents count. The registered spelling is
// kept verbatim. Storage prefixes are not part of
// the name: only formula call resolution strips them, through
// `strip_storage_prefix`. The table refuses a name the evaluator already
// gives a meaning to (a built-in under any profile, a lazy or special form,
// TRUE / FALSE, a localized function name of any locale, another host
// function); names reserved by the file formats are refused by
// `Workbook::add_host_function`, the only registration path. The table owns
// each entry's `user_data` from a successful `add` on and releases it exactly
// once.

#ifndef FORMULON_EVAL_HOST_FUNCTIONS_H_
#define FORMULON_EVAL_HOST_FUNCTIONS_H_

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "eval/host_call.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace eval {

class FunctionRegistry;

/// Execution protocol of a host registration.
enum class HostFunctionMode : std::int32_t { kSync = 0, kAsync = 1, kStream = 2 };

/// Called for an outstanding token that has been cancelled.
using HostCancelCallback = void (*)(std::uint64_t token, void* user_data);

/// How a parameter's argument is evaluated and passed.
enum class HostParamKind : std::int32_t {
  kValue = 0,      ///< One value; an array argument calls once per element.
  kArray = 1,      ///< A 2-D array of values; a scalar is 1x1.
  kReference = 2,  ///< A reference, passed area by area.
};

/// Most parameters a host function may declare, Excel's argument limit.
// @limit: excel
inline constexpr std::size_t kMaxHostFunctionParams = 255U;

/// One declared parameter.
struct HostParamSpec {
  std::string name;
  /// Absent when there is none; an empty description is refused.
  std::optional<std::string> description;
  HostParamKind kind = HostParamKind::kValue;
  bool optional = false;
};

/// The registration record of one host function.
struct HostFunctionSpec {
  std::string name;
  /// Absent when there is none; an empty description is refused.
  std::optional<std::string> description;
  std::vector<HostParamSpec> params;
  /// How many trailing parameters repeat as a group; 0 when none do.
  std::uint32_t repeating_count = 0;
  bool recalc_always = false;
  bool thread_safe = false;
  HostFunctionCallback callback = nullptr;
  void* user_data = nullptr;
  /// Called once with `user_data` when the entry is released, even when
  /// `user_data` is null; null when nothing is to be released.
  HostUserDataFree free_user_data = nullptr;
  /// How the callback delivers its result.
  HostFunctionMode mode = HostFunctionMode::kSync;
  /// Required for async and streaming calls and absent for synchronous calls.
  HostCancelCallback on_cancel = nullptr;

  /// Declared parameters; at most `kMaxHostFunctionParams` once registered.
  std::uint32_t param_count() const noexcept { return static_cast<std::uint32_t>(params.size()); }

  /// Fewest arguments a call takes: the required parameters.
  std::uint32_t min_arity() const noexcept;

  /// Most arguments a call takes: the parameter count, or with a repeating
  /// group of `r`, as many whole groups as fit within 255 arguments.
  std::uint32_t max_arity() const noexcept;

  /// Whether a call with `count` arguments is valid: within the arity, and
  /// past the declared parameters only in whole repeating groups.
  bool accepts_arg_count(std::uint32_t count) const noexcept;

  /// The kind of the parameter argument `index` binds to, repeating groups
  /// included. Precondition: `index < max_arity()`.
  HostParamKind param_kind(std::uint32_t index) const noexcept;
};

/// `name` without the longest of `_xlfn._xlws.`, `_xlfn.`, `_xll.` and
/// `_xludf.` it starts with (ASCII case-insensitive; exactly one is removed),
/// the spelling a stored call is resolved by; `name` itself when it starts
/// with none or is only that prefix.
std::string_view strip_storage_prefix(std::string_view name) noexcept;

/// Callbacks shared by the registration and queued cancellations.
struct HostRegistration {
  std::size_t ref_count = 1;
  HostCancelCallback on_cancel = nullptr;
  HostUserDataFree free_user_data = nullptr;
  void* user_data = nullptr;
  std::string name;
  HostRegistration* release_next = nullptr;

  /// Releases the last reference after the owning store's locks have been released.
  static void destroy(HostRegistration* registration);
};

/// A registered host function.
struct HostFunctionEntry {
  /// Unique within the table's life, increasing with each registration.
  std::uint64_t id = 0;
  /// Deep copy of the registration; `spec.name` is the registered spelling.
  HostFunctionSpec spec;
  std::unique_ptr<HostRegistration> registration;
};

/// The host functions of one workbook, in registration order. Entries keep
/// their address, and their strings stay valid, until they are detached.
/// Not thread-safe: the owner serializes registration against evaluation.
class HostFunctionTable {
 public:
  /// Extra reservation consulted after the table's own, on the registered name.
  using ReservedNamePredicate = bool (*)(std::string_view name);

  HostFunctionTable() = default;
  /// The table must be empty at destruction.
  ~HostFunctionTable();
  HostFunctionTable(const HostFunctionTable&) = delete;
  HostFunctionTable& operator=(const HostFunctionTable&) = delete;
  HostFunctionTable(HostFunctionTable&&) = delete;
  HostFunctionTable& operator=(HostFunctionTable&&) = delete;

  /// Registers `spec` and takes ownership of its `user_data`. Fails, leaving
  /// `user_data` with the caller, with
  ///   * `kBindingNullPointer` when `callback` is null,
  ///   * `kInvalidArgument` for a name that is not well-formed UTF-8, is no
  ///     valid defined name, opens with `_` or U+FF3F, holds `?`, `\`,
  ///     U+FF1F, U+FF3C or U+FEFF, or reads as an A1 or any locale's R1C1
  ///     reference; for an empty function or
  ///     parameter description, more than `kMaxHostFunctionParams`
  ///     parameters, a parameter kind out of range, `repeating_count` above
  ///     the parameter count, or a required parameter after an optional one,
  ///   * `kAlreadyExists` for a name equal, under the key a written defined
  ///     name collides under (`sheet_names::write_collides`), to a host
  ///     function, a built-in of `registry`, a lazy or special form,
  ///     TRUE / FALSE or a localized function name of any locale; or for a
  ///     name `also_reserved` accepts.
  Expected<const HostFunctionEntry*, Error> add(HostFunctionSpec spec, const FunctionRegistry& registry,
                                                ReservedNamePredicate also_reserved = nullptr);

  /// Checks every registration refusal without changing the table.
  Expected<void, Error> check_add(const HostFunctionSpec& spec, const FunctionRegistry& registry,
                                  ReservedNamePredicate also_reserved = nullptr) const;

  /// Detaches one entry; the caller owns its registration reference.
  Expected<std::unique_ptr<HostFunctionEntry>, Error> detach(std::string_view name);

  /// Returns the entry `name` resolves to, or its not-found error.
  Expected<const HostFunctionEntry*, Error> check_detach(std::string_view name) const;

  /// Detaches all entries in registration order and transfers ownership.
  std::vector<std::unique_ptr<HostFunctionEntry>> detach_all();

  std::size_t size() const noexcept { return entries_.size(); }

  /// Precondition: `index < size()`.
  const HostFunctionEntry& at(std::size_t index) const noexcept { return *entries_[index]; }

  /// The function `name` resolves to as a typed defined name does
  /// (`sheet_names::resolve_by`: exact, else narrow fold, else the single
  /// wide-fold match), or null. Its `spec.name` is the registered spelling.
  const HostFunctionEntry* find(std::string_view name) const;

  /// Advances on every registration, detachment, and non-empty detach_all.
  std::uint64_t generation() const noexcept { return generation_; }

 private:
  std::vector<std::unique_ptr<HostFunctionEntry>> entries_;
  std::uint64_t next_id_ = 1;
  std::uint64_t generation_ = 0;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_HOST_FUNCTIONS_H_
