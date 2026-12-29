#include "eval/reader_key_index.h"

#include <algorithm>
#include <cassert>
#include <utility>
#include <vector>

namespace formulon::eval {

void ReaderKeyIndex::add(CellNodeId reader, std::int32_t scope, const std::string& key) {
  auto pooled = pool_.find(key);
  if (pooled == pool_.end()) {
    pooled = pool_.emplace(key, static_cast<std::uint32_t>(spellings_.size())).first;
    spellings_.push_back(&pooled->first);
  }
  const std::uint64_t packed = pack(scope, pooled->second);
  std::vector<Slot>& slots = keys_by_reader_[reader];
  for (const Slot& slot : slots) {
    if (slot.key == packed) {
      return;
    }
  }
  std::vector<CellNodeId>& readers = readers_by_key_[packed];
  slots.push_back(Slot{packed, static_cast<std::uint32_t>(readers.size())});
  readers.push_back(reader);
}

void ReaderKeyIndex::erase_reader(CellNodeId reader) {
  const auto it = keys_by_reader_.find(reader);
  if (it == keys_by_reader_.end()) {
    return;
  }
  for (const Slot& slot : it->second) {
    const auto list = readers_by_key_.find(slot.key);
    assert(list != readers_by_key_.end() && list->second[slot.index] == reader);
    std::vector<CellNodeId>& readers = list->second;
    const CellNodeId last = readers.back();
    readers[slot.index] = last;
    readers.pop_back();
    if (readers.empty()) {
      readers_by_key_.erase(list);
      continue;
    }
    if (last != reader) {
      // The reader swapped into the hole records its new position.
      for (Slot& moved : keys_by_reader_[last]) {
        if (moved.key == slot.key) {
          moved.index = slot.index;
          break;
        }
      }
    }
  }
  keys_by_reader_.erase(it);
}

void ReaderKeyIndex::rekey(const CellRelocation& relocation) {
  std::vector<CellNodeId> removed;
  for (const auto& entry : keys_by_reader_) {
    CellNodeId to = entry.first;
    if (!relocation.relocate(to)) {
      removed.push_back(entry.first);
    }
  }
  for (const CellNodeId reader : removed) {
    erase_reader(reader);
  }
  for (auto& [key, readers] : readers_by_key_) {
    (void)key;
    for (CellNodeId& reader : readers) {
      (void)relocation.relocate(reader);
    }
  }
  (void)relocate_keys(keys_by_reader_, relocation);
}

void ReaderKeyIndex::rename_key(std::int32_t scope, const std::string& from, const std::string& to) {
  const auto pooled = pool_.find(from);
  if (pooled == pool_.end() || from == to) {
    return;
  }
  const std::uint64_t packed = pack(scope, pooled->second);
  const auto list = readers_by_key_.find(packed);
  if (list == readers_by_key_.end()) {
    return;
  }
  const std::vector<CellNodeId> readers = std::move(list->second);
  readers_by_key_.erase(list);
  for (const CellNodeId reader : readers) {
    std::vector<Slot>& slots = keys_by_reader_[reader];
    slots.erase(std::remove_if(slots.begin(), slots.end(), [packed](const Slot& slot) { return slot.key == packed; }),
                slots.end());
    add(reader, scope, to);
  }
}

void ReaderKeyIndex::append_key_readers(std::uint64_t key, std::vector<CellNodeId>& out) const {
  const auto it = readers_by_key_.find(key);
  if (it != readers_by_key_.end()) {
    out.insert(out.end(), it->second.begin(), it->second.end());
  }
}

void ReaderKeyIndex::append_readers(std::int32_t scope, std::string_view key, std::vector<CellNodeId>& out) const {
  const auto pooled = pool_.find(std::string(key));
  if (pooled == pool_.end()) {
    return;
  }
  append_key_readers(pack(scope, pooled->second), out);
  if (scope != kAnyScope) {
    append_key_readers(pack(kAnyScope, pooled->second), out);
  }
}

void ReaderKeyIndex::clear() noexcept {
  pool_.clear();
  spellings_.clear();
  keys_by_reader_.clear();
  readers_by_key_.clear();
}

}  // namespace formulon::eval
