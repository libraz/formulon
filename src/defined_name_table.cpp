#include "defined_name_table.h"

#include <algorithm>
#include <cassert>
#include <optional>

#include "sheet_name.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"

namespace formulon {

namespace {

// Index keys sort by scope, then key bytes, then position.
template <typename Key>
bool key_less(const Key& lhs, const Key& rhs) {
  if (lhs.scope != rhs.scope) {
    return lhs.scope < rhs.scope;
  }
  if (lhs.key != rhs.key) {
    return lhs.key < rhs.key;
  }
  return lhs.index < rhs.index;
}

}  // namespace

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
  sort_by_index(exact_, key_less<Key>);
  sort_by_index(fold_, key_less<Key>);
  sort_by_index(wide_, key_less<Key>);
  sort_by_index(scopes_, [](std::int32_t lhs, std::int32_t rhs) { return lhs < rhs; });
  scopes_.erase(std::unique(scopes_.begin(), scopes_.end()), scopes_.end());
}

void DefinedNameIndex::insert(const DefinedName& entry, std::uint32_t index) {
  const auto place = [](std::vector<Key>& keys, Key key) {
    keys.insert(std::upper_bound(keys.begin(), keys.end(), key, key_less<Key>), std::move(key));
  };
  place(exact_, Key{entry.local_sheet_id, index, entry.name});
  place(fold_, Key{entry.local_sheet_id, index, collection_names::fold_key(entry.name)});
  if (std::optional<std::string> wide = sheet_names::wide_key(entry.name); wide.has_value()) {
    place(wide_, Key{entry.local_sheet_id, index, std::move(*wide)});
  }
  const auto scope = std::lower_bound(scopes_.begin(), scopes_.end(), entry.local_sheet_id);
  if (scope == scopes_.end() || *scope != entry.local_sheet_id) {
    scopes_.insert(scope, entry.local_sheet_id);
  }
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

std::size_t DefinedNameIndex::first_wide(std::string_view name, NameScope scopes) const {
  std::size_t found = kNotFound;
  if (const std::optional<std::string> wide = sheet_names::wide_key(name); wide.has_value()) {
    for_each_scope(scopes, [&](std::int32_t scope) { found = std::min(found, first_in(wide_, scope, *wide)); });
  }
  return found;
}

bool DefinedNameIndex::collides(std::string_view name, NameScope scopes) const {
  if (has_narrow(name, scopes)) {
    return true;
  }
  return first_wide(name, scopes) != kNotFound;
}

DefinedNameTable::DefinedNameTable(const DefinedNameTable& other) : entries_(other.entries_) {}

DefinedNameTable::~DefinedNameTable() = default;

DefinedNameTable& DefinedNameTable::operator=(const DefinedNameTable& other) {
  if (this != &other) {
    assert_no_body_readers();
    entries_ = other.entries_;
    ++generation_;
  }
  return *this;
}

DefinedNameTable::DefinedNameTable(DefinedNameTable&& other) noexcept
    : entries_(std::move(other.entries_)),
      generation_(other.generation_),
      cache_(std::move(other.cache_)),
      mentions_(std::move(other.mentions_)) {
  other.entries_.clear();
  other.cache_ = std::make_unique<Cache>();
  other.mentions_ = std::make_unique<MentionMap>();
}

DefinedNameTable& DefinedNameTable::operator=(DefinedNameTable&& other) noexcept {
  if (this != &other) {
    assert_no_body_readers();
    entries_ = std::move(other.entries_);
    generation_ = other.generation_;
    cache_ = std::move(other.cache_);
    mentions_ = std::move(other.mentions_);
    other.entries_.clear();
    other.cache_ = std::make_unique<Cache>();
    other.mentions_ = std::make_unique<MentionMap>();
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

void DefinedNameTable::append(DefinedName entry) {
  const std::uint64_t before = generation_;
  {
    const Bump bump(*this);
    entries_.push_back(std::move(entry));
  }
  const auto position = static_cast<std::uint32_t>(entries_.size() - 1U);
  requeue_mentions(before, position, false);
  Cache& cache = *cache_;
  const std::lock_guard<std::mutex> guard(cache.mutex);
  if (cache.built.load(std::memory_order_relaxed) == before) {
    cache.index.insert(entries_.back(), position);
    cache.built.store(generation_, std::memory_order_release);
  }
  if (cache.bodies_built.load(std::memory_order_relaxed) == before) {
    cache.bodies.emplace_back();
    // Atomics do not move, so the published slots are copied into a longer vector.
    std::vector<std::atomic<const ParsedBody*>> published(entries_.size());
    for (std::size_t i = 0; i < position; ++i) {
      published[i].store(cache.published[i].load(std::memory_order_relaxed), std::memory_order_relaxed);
    }
    cache.published = std::move(published);
    cache.bodies_built.store(generation_, std::memory_order_release);
  }
}

const parser::AstNode* DefinedNameTable::parsed_body(const DefinedName& entry, BodyParser parse) const {
  const auto position = static_cast<std::size_t>(&entry - entries_.data());
  assert(&entry >= entries_.data() && position < entries_.size());
  Cache& cache = *cache_;
  if (cache.bodies_built.load(std::memory_order_acquire) == generation_) {
    if (const ParsedBody* body = cache.published[position].load(std::memory_order_acquire)) {
      return body->root;
    }
  }
  const std::lock_guard<std::mutex> guard(cache.mutex);
  // A generation is only ever read after the write that made it, so no reader holds a body of an older one.
  if (cache.bodies_built.load(std::memory_order_relaxed) != generation_) {
    cache.bodies = std::vector<std::unique_ptr<ParsedBody>>(entries_.size());
    cache.published = std::vector<std::atomic<const ParsedBody*>>(entries_.size());
    cache.bodies_built.store(generation_, std::memory_order_release);
  }
  std::unique_ptr<ParsedBody>& slot = cache.bodies[position];
  if (slot == nullptr) {
    slot = std::make_unique<ParsedBody>();
    slot->text = entry.formula;
    const std::string_view src = strip_formula_prefix(slot->text);
    slot->root = src.empty() ? nullptr : parse(src, slot->arena);
    cache.published[position].store(slot.get(), std::memory_order_release);
  }
  return slot->root;
}

void DefinedNameTable::forget_body(std::size_t i) noexcept {
  assert_no_body_readers();
  {
    Cache& cache = *cache_;
    const std::lock_guard<std::mutex> guard(cache.mutex);
    if (cache.bodies_built.load(std::memory_order_relaxed) == generation_ && i < cache.bodies.size()) {
      cache.published[i].store(nullptr, std::memory_order_relaxed);
      cache.bodies[i].reset();
    }
  }
  requeue_mentions(generation_, static_cast<std::uint32_t>(i), true);
}

#ifndef NDEBUG
DefinedNameTable::MentionUse::MentionUse(MentionMap& map) noexcept : map_(map) {
  [[maybe_unused]] const bool entered = map_.busy.exchange(true, std::memory_order_acq_rel);
  assert(!entered);
}
DefinedNameTable::MentionUse::~MentionUse() {
  map_.busy.store(false, std::memory_order_release);
}
#else
DefinedNameTable::MentionUse::MentionUse(MentionMap&) noexcept {}
DefinedNameTable::MentionUse::~MentionUse() = default;
#endif

void DefinedNameTable::requeue_mentions(std::uint64_t before, std::uint32_t position, bool rewritten) {
  MentionMap& map = *mentions_;
  const MentionUse use(map);
  if (map.built != before) {
    return;
  }
  // Each rewrite leaves its old postings behind; past one per entry, a rebuild costs less than carrying them.
  if (rewritten && ++map.requeued > entries_.size()) {
    map.built = kUnbuilt;
    return;
  }
  map.pending.push_back(position);
  map.built = generation_;
}

namespace {

void sort_unique_positions(std::vector<std::uint32_t>& positions) {
  sort_by_index(positions, [](std::uint32_t lhs, std::uint32_t rhs) { return lhs < rhs; });
  positions.erase(std::unique(positions.begin(), positions.end()), positions.end());
}

}  // namespace

void DefinedNameTable::index_mentions(BodyParser parse, MentionLister list) const {
  MentionMap& map = *mentions_;
  if (map.built != generation_) {
    map.fold.clear();
    map.wide.clear();
    map.unparsed.clear();
    map.pending.resize(entries_.size());
    for (std::size_t i = 0; i < entries_.size(); ++i) {
      map.pending[i] = static_cast<std::uint32_t>(i);
    }
    map.requeued = 0;
    map.built = generation_;
  }
  const auto post = [](std::vector<std::uint32_t>& postings, std::uint32_t position) {
    if (postings.empty() || postings.back() != position) {
      postings.push_back(position);
    }
  };
  std::vector<std::string_view> mentions;
  for (const std::uint32_t position : map.pending) {
    const parser::AstNode* root = parsed_body(entries_[position], parse);
    if (root == nullptr) {
      map.unparsed.push_back(position);
      continue;
    }
    mentions.clear();
    list(*root, mentions);
    for (const std::string_view mention : mentions) {
      post(map.fold[collection_names::fold_key(mention)], position);
      if (std::optional<std::string> wide = sheet_names::wide_key(mention); wide.has_value()) {
        post(map.wide[std::move(*wide)], position);
      }
    }
  }
  map.pending.clear();
}

std::vector<std::uint32_t> DefinedNameTable::mentioning(std::string_view name, BodyParser parse,
                                                        MentionLister list) const {
  MentionMap& map = *mentions_;
  const MentionUse use(map);
  index_mentions(parse, list);
  std::vector<std::uint32_t> found;
  const auto gather = [&found](const auto& postings, const std::string& key) {
    if (const auto it = postings.find(key); it != postings.end()) {
      found.insert(found.end(), it->second.begin(), it->second.end());
    }
  };
  gather(map.fold, collection_names::fold_key(name));
  if (const std::optional<std::string> wide = sheet_names::wide_key(name); wide.has_value()) {
    gather(map.wide, *wide);
  }
  sort_unique_positions(found);
  return found;
}

std::vector<std::uint32_t> DefinedNameTable::unparsed(BodyParser parse, MentionLister list) const {
  MentionMap& map = *mentions_;
  const MentionUse use(map);
  index_mentions(parse, list);
  std::vector<std::uint32_t> found = map.unparsed;
  sort_unique_positions(found);
  return found;
}

#ifndef NDEBUG
DefinedNameTable::BodyReadScope::BodyReadScope(const DefinedNameTable& table) noexcept : table_(table) {
  table_.cache_->body_readers.fetch_add(1, std::memory_order_acq_rel);
}
DefinedNameTable::BodyReadScope::~BodyReadScope() {
  table_.cache_->body_readers.fetch_sub(1, std::memory_order_acq_rel);
}
#else
DefinedNameTable::BodyReadScope::BodyReadScope(const DefinedNameTable&) noexcept {}
DefinedNameTable::BodyReadScope::~BodyReadScope() = default;
#endif

}  // namespace formulon
