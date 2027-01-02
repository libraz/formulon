//
// Many-to-many index between formula cells and the names (defined names, tables) their registration looked up,
// so an edit that changes a name finds the formulas whose dependencies it can change without walking every
// formula. Keys are a scope and a pooled spelling (`name_record_key`); a table key uses scope 0.
//
// Removal is swap-pop through a per-reader position index, the scheme `RangeDepIndex` uses for owners. Not
// thread-safe: the recalc engine mutates it under its own mutex.

#ifndef FORMULON_EVAL_READER_KEY_INDEX_H_
#define FORMULON_EVAL_READER_KEY_INDEX_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"

namespace formulon::eval {

class ReaderKeyIndex {
 public:
  /// A record scope that matches a query in any scope (`NameRefKey::kAnyScope`).
  static constexpr std::int32_t kAnyScope = NameRefKey::kAnyScope;

  /// Records that `reader` looked up `key` in `scope`. Idempotent.
  void add(CellNodeId reader, std::int32_t scope, const std::string& key);

  /// Drops every record of `reader`. Safe on a reader with none.
  void erase_reader(CellNodeId reader);

  /// Moves every reader `relocation` relocates and drops every reader it removes.
  void rekey(const CellRelocation& relocation);

  /// Files every reader recorded for (`scope`, `from`) under (`scope`, `to`) instead.
  void rename_key(std::int32_t scope, const std::string& from, const std::string& to);

  /// Appends the readers recorded for (`scope`, `key`) and for (`kAnyScope`, `key`) to `out`, unsorted and
  /// possibly repeated.
  void append_readers(std::int32_t scope, std::string_view key, std::vector<CellNodeId>& out) const;

  void clear() noexcept;

  /// Invokes `fn(CellNodeId reader, std::int32_t scope, const std::string& key)` once per record.
  template <typename Fn>
  void for_each(Fn&& fn) const {
    for (const auto& [reader, slots] : keys_by_reader_) {
      for (const Slot& slot : slots) {
        fn(reader, scope_of(slot.key), *spellings_[pooled_id_of(slot.key)]);
      }
    }
  }

 private:
  // A record of one reader: the packed key and the reader's position in that key's reader list.
  struct Slot {
    std::uint64_t key = 0;
    std::uint32_t index = 0;
  };

  static std::uint64_t pack(std::int32_t scope, std::uint32_t pooled_id) noexcept {
    return (static_cast<std::uint64_t>(static_cast<std::uint32_t>(scope)) << 32U) | pooled_id;
  }
  static std::int32_t scope_of(std::uint64_t key) noexcept { return static_cast<std::int32_t>(key >> 32U); }
  static std::uint32_t pooled_id_of(std::uint64_t key) noexcept { return static_cast<std::uint32_t>(key); }

  void append_key_readers(std::uint64_t key, std::vector<CellNodeId>& out) const;

  // Spellings never leave the pool before `clear`; `spellings_` points into its node-stable keys.
  std::unordered_map<std::string, std::uint32_t> pool_;
  std::vector<const std::string*> spellings_;
  std::unordered_map<CellNodeId, std::vector<Slot>, CellNodeIdHash> keys_by_reader_;
  std::unordered_map<std::uint64_t, std::vector<CellNodeId>> readers_by_key_;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_READER_KEY_INDEX_H_
