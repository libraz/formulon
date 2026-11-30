#ifndef FORMULON_EVAL_HOST_TOKENS_H_
#define FORMULON_EVAL_HOST_TOKENS_H_

#include <atomic>
#include <cstdint>
#include <memory>
#include <optional>
#include <string_view>
#include <vector>

#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {

class Arena;
class PictureTable;

namespace eval {

struct CellNodeId;
struct HostArg;
struct HostFunctionEntry;
class RecalcEngine;
enum class HostCallOutcome : std::uint8_t;

using HostTouchSet = std::vector<std::uint64_t>;

struct HostTokenClaim {
  std::uint64_t seq = 0;
  bool invoke = false;
  Value value = Value::error(ErrorCode::Busy);
};

/// Owns the asynchronous call records and the cells that currently use them.
class HostTokenStore {
 public:
  using ResultListener = void (*)(std::uint64_t token, void* user_data);
  using PostTestHook = void (*)(std::uint64_t token, void* user_data);

  HostTokenStore();
  ~HostTokenStore();
  HostTokenStore(const HostTokenStore&) = delete;
  HostTokenStore& operator=(const HostTokenStore&) = delete;
  HostTokenStore(HostTokenStore&&) = delete;
  HostTokenStore& operator=(HostTokenStore&&) = delete;

  /// Finds a matching call or claims a new invocation when the context permits it.
  HostTokenClaim lookup_or_claim(const HostFunctionEntry& entry, bool date1904, const HostArg* args,
                                 std::uint32_t arg_count, Arena& arena, bool allow_claim);
  /// Assigns a public token to an invocation that has claimed a key.
  Expected<std::uint64_t, Error> create_token(std::uint64_t seq);
  /// Records the callback outcome and returns what the evaluating cell sees.
  Value finish(std::uint64_t seq, HostCallOutcome outcome, bool has_result, Value immediate);

  /// Queues a scalar value, or ends a stream when value is null and is_final is true.
  Expected<void, Error> post_value(std::uint64_t token, const Value* value, bool is_final);
  /// Queues an array whose elements are supplied in row-major order.
  Expected<void, Error> post_array(std::uint64_t token, std::uint32_t rows, std::uint32_t columns, const Value* values,
                                   bool is_final);
  /// Queues a terminal failure to be reported by the next drain.
  Expected<void, Error> post_failure(std::uint64_t token, std::optional<std::string_view> message);
  /// Replaces the listener and waits for earlier generations unless called from a listener.
  void set_listener(ResultListener listener, void* user_data);
  /// Parks a C++ test post just before it checks admission.
  void set_pre_admission_hook_for_testing(PostTestHook hook, void* user_data);
  /// Parks a C++ test post after admission and before listener dispatch.
  void set_in_flight_hook_for_testing(PostTestHook hook, void* user_data);
  /// Signals a C++ test once closing starts and before it waits for posts.
  void set_close_observer_for_testing(std::atomic<bool>* observer);
  /// Returns whether any token still awaits its first delivery.
  bool has_pending() const noexcept;
  /// Returns whether deliveries are queued for a recalc.
  bool has_posts() const;
  /// Returns whether the store can move with its owning workbook.
  bool quiescent() const;

  /// Replaces a cell's subscriptions with those used by its committed evaluation.
  /// The sequence numbers in `touches` must be sorted and unique.
  void commit_cell(CellNodeId cell, const HostTouchSet& touches);
  /// Drops the subscriptions of a cell that is no longer evaluated.
  void release_cell(CellNodeId cell);
  /// Copies the subscriptions associated with a cached value.
  HostTouchSet capture_touches(CellNodeId cell) const;
  /// Drops every cell's subscriptions before a workbook-wide formula reindex; calls survive until sweep.
  void suspend_all_cells();

  /// Applies queued deliveries and marks their subscribers dirty.
  void drain(RecalcEngine& engine, const PictureTable& pictures);
  /// Cancels unused calls once all dirty formulas have committed.
  void sweep();
  /// Drops resolved ASYNC keys and failed keys before a full recalc.
  void invalidate_completed();
  /// Cancels and forgets every invocation of a registration detached from the table.
  void detach_entry(HostFunctionEntry& entry);
  /// Delivers queued cancellations and final releases without holding the store lock.
  void flush();
  /// Refuses new posts, waits for admitted posts, and delivers outstanding cancellations.
  void close();

  /// Sets the next id used by create_token; intended for C++ tests only.
  void set_next_token_id_for_testing(std::uint64_t next_id);

 private:
  struct Impl;
  std::unique_ptr<Impl> impl_;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_HOST_TOKENS_H_
