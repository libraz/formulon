#include "defined_name_table.h"

#include <algorithm>
#include <optional>

#include "sheet_name.h"
#include "utils/index_sort.h"

namespace formulon {

DefinedNameIndex::DefinedNameIndex(const std::vector<DefinedName>& names) {
  exact_.reserve(names.size());
  fold_.reserve(names.size());
  wide_.reserve(names.size());
  scopes_.reserve(names.size());
  for (std::size_t i = 0; i < names.size(); ++i) {
    const DefinedName& entry = names[i];
    const auto index = static_cast<std::uint32_t>(i);
    exact_.push_back(Key{entry.local_sheet_id, index, entry.name});
    fold_.push_back(Key{entry.local_sheet_id, index, collection_names::fold_key(entry.name)});
    if (std::optional<std::string> wide = sheet_names::wide_key(entry.name); wide.has_value()) {
      wide_.push_back(Key{entry.local_sheet_id, index, std::move(*wide)});
    }
    scopes_.push_back(entry.local_sheet_id);
  }
  const auto key_less = [](const Key& lhs, const Key& rhs) {
    if (lhs.scope != rhs.scope) {
      return lhs.scope < rhs.scope;
    }
    if (lhs.key != rhs.key) {
      return lhs.key < rhs.key;
    }
    return lhs.index < rhs.index;
  };
  sort_by_index(exact_, key_less);
  sort_by_index(fold_, key_less);
  sort_by_index(wide_, key_less);
  sort_by_index(scopes_, [](std::int32_t lhs, std::int32_t rhs) { return lhs < rhs; });
  scopes_.erase(std::unique(scopes_.begin(), scopes_.end()), scopes_.end());
}

namespace {

// The run of `keys` (sorted by scope, key, index) holding `scope` and `key`.
template <typename Keys>
auto key_range(const Keys& keys, std::int32_t scope, std::string_view key) {
  const auto before = [](const auto& entry, const std::pair<std::int32_t, std::string_view>& probe) {
    return entry.scope != probe.first ? entry.scope < probe.first : std::string_view(entry.key) < probe.second;
  };
  const auto after = [](const std::pair<std::int32_t, std::string_view>& probe, const auto& entry) {
    return probe.first != entry.scope ? probe.first < entry.scope : probe.second < std::string_view(entry.key);
  };
  const std::pair<std::int32_t, std::string_view> probe{scope, key};
  return std::make_pair(std::lower_bound(keys.begin(), keys.end(), probe, before),
                        std::upper_bound(keys.begin(), keys.end(), probe, after));
}

}  // namespace

std::size_t DefinedNameIndex::first_in(const std::vector<Key>& keys, std::int32_t scope, std::string_view key) const {
  const auto [first, last] = key_range(keys, scope, key);
  return first == last ? kNotFound : first->index;
}

std::size_t DefinedNameIndex::count_in(const std::vector<Key>& keys, std::int32_t scope, std::string_view key) const {
  const auto [first, last] = key_range(keys, scope, key);
  return static_cast<std::size_t>(last - first);
}

bool DefinedNameIndex::has_scope(std::int32_t scope) const {
  return std::binary_search(scopes_.begin(), scopes_.end(), scope);
}

template <typename Visit>
bool DefinedNameIndex::for_each_scope(NameScope scopes, const Visit& visit) const {
  if (scopes.kind == NameScope::Kind::kOnly) {
    if (!has_scope(scopes.id)) {
      return false;
    }
    visit(scopes.id);
    return true;
  }
  bool any = false;
  for (const std::int32_t scope : scopes_) {
    if (scopes.kind == NameScope::Kind::kBook && scope >= 0) {
      break;
    }
    visit(scope);
    any = true;
  }
  return any;
}

std::size_t DefinedNameIndex::resolve(std::string_view name, NameScope scopes) const {
  std::size_t found = kNotFound;
  const auto first_of = [&found, this](const std::vector<Key>& keys, std::string_view key) {
    const std::vector<Key>* list = &keys;
    return [&found, list, key, this](std::int32_t scope) { found = std::min(found, first_in(*list, scope, key)); };
  };
  // An empty scope misses before any key is computed.
  if (!for_each_scope(scopes, first_of(exact_, name)) || found != kNotFound) {
    return found;
  }
  const std::string fold = collection_names::fold_key(name);
  for_each_scope(scopes, first_of(fold_, fold));
  if (found != kNotFound) {
    return found;
  }
  const std::optional<std::string> wide = sheet_names::wide_key(name);
  if (!wide.has_value()) {
    return kNotFound;
  }
  std::size_t matches = 0;
  for_each_scope(scopes, [&](std::int32_t scope) {
    if (const std::size_t count = count_in(wide_, scope, *wide); count != 0U) {
      matches += count;
      found = first_in(wide_, scope, *wide);
    }
  });
  return matches == 1U ? found : kNotFound;
}

std::size_t DefinedNameIndex::resolve_local_then_book(std::string_view name, std::int32_t scope) const {
  if (scope >= 0) {
    if (const std::size_t local = resolve(name, NameScope::only(scope)); local != kNotFound) {
      return local;
    }
  }
  return resolve(name, NameScope::book());
}

std::size_t DefinedNameIndex::resolve_self_book(std::string_view name, std::size_t sheet_count) const {
  if (const std::size_t book = resolve(name, NameScope::book()); book != kNotFound) {
    return book;
  }
  for (const std::int32_t scope : scopes_) {
    if (scope < 0) {
      continue;
    }
    if (static_cast<std::size_t>(scope) >= sheet_count) {
      break;
    }
    if (const std::size_t local = resolve(name, NameScope::only(scope)); local != kNotFound) {
      return local;
    }
  }
  return kNotFound;
}

bool DefinedNameIndex::has_narrow(std::string_view name, NameScope scopes) const {
  bool hit = false;
  std::string fold;
  bool keyed = false;
  for_each_scope(scopes, [&](std::int32_t scope) {
    if (!keyed) {
      fold = collection_names::fold_key(name);
      keyed = true;
    }
    hit = hit || count_in(fold_, scope, fold) != 0U;
  });
  return hit;
}

bool DefinedNameIndex::collides(std::string_view name, NameScope scopes) const {
  if (has_narrow(name, scopes)) {
    return true;
  }
  const std::optional<std::string> wide = sheet_names::wide_key(name);
  bool hit = false;
  if (wide.has_value()) {
    for_each_scope(scopes, [&](std::int32_t scope) { hit = hit || count_in(wide_, scope, *wide) != 0U; });
  }
  return hit;
}

DefinedNameTable::DefinedNameTable(const DefinedNameTable& other) : entries_(other.entries_) {}

DefinedNameTable& DefinedNameTable::operator=(const DefinedNameTable& other) {
  if (this != &other) {
    entries_ = other.entries_;
    ++generation_;
  }
  return *this;
}

DefinedNameTable::DefinedNameTable(DefinedNameTable&& other) noexcept
    : entries_(std::move(other.entries_)), generation_(other.generation_), cache_(std::move(other.cache_)) {
  other.entries_.clear();
  other.cache_ = std::make_unique<Cache>();
}

DefinedNameTable& DefinedNameTable::operator=(DefinedNameTable&& other) noexcept {
  if (this != &other) {
    entries_ = std::move(other.entries_);
    generation_ = other.generation_;
    cache_ = std::move(other.cache_);
    other.entries_.clear();
    other.cache_ = std::make_unique<Cache>();
  }
  return *this;
}

const DefinedNameIndex& DefinedNameTable::index() const {
  Cache& cache = *cache_;
  if (cache.built.load(std::memory_order_acquire) != generation_) {
    const std::lock_guard<std::mutex> guard(cache.mutex);
    if (cache.built.load(std::memory_order_relaxed) != generation_) {
      cache.index = DefinedNameIndex(entries_);
      cache.built.store(generation_, std::memory_order_release);
    }
  }
  return cache.index;
}

}  // namespace formulon
