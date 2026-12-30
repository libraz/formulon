// The workbook's defined-name list and the index every lookup by spelling and
// scope goes through.
//
// `DefinedNameIndex` answers exactly what a linear `sheet_names::resolve_by`
// over the list answers (first exact, else first narrow, else the single wide
// match), from sorted per-pass keys: bytes, `collection_names::fold_key` and
// `sheet_names::wide_key`. A name or query with no wide key (malformed UTF-8)
// takes no part in the wide pass, as `wide_equal` never holds for it.
//
// `DefinedNameTable` owns the list and builds its index lazily, once per
// generation. Every write that can change a name, a scope or a position goes
// through `edit`, which bumps the generation; `formula` writes a body and
// leaves the index alone. `append` bumps it too but carries a built index and
// the other entries' parsed bodies forward, and the attribute writers
// (`set_hidden`, `set_comment`) touch nothing a lookup or a body reads.
// The mention map (`mentioning`) follows the same writes: `edit` drops it,
// `append` and a `formula` write queue the one entry for re-indexing. It is
// read only by writes, so it shares their lock and takes none of its own.
// Lookups may run concurrently (recalc layers) and race only to build the
// index or a parsed body; writes run under the engine's compound lock, which
// no recalc overlaps.

#ifndef FORMULON_DEFINED_NAME_TABLE_H_
#define FORMULON_DEFINED_NAME_TABLE_H_

#include <atomic>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "utils/arena.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

/// The scopes a lookup searches: one `local_sheet_id` compared with `==`,
/// workbook scope (every id below zero), or every scope.
struct NameScope {
  enum class Kind : std::uint8_t { kOnly, kBook, kAny };

  static NameScope only(std::int32_t id) noexcept { return NameScope{id, Kind::kOnly}; }
  static NameScope book() noexcept { return NameScope{-1, Kind::kBook}; }
  static NameScope any() noexcept { return NameScope{-1, Kind::kAny}; }

  std::int32_t id;
  Kind kind;
};

class DefinedNameIndex {
 public:
  /// Returned when nothing resolves.
  static constexpr std::size_t kNotFound = static_cast<std::size_t>(-1);

  DefinedNameIndex() = default;
  explicit DefinedNameIndex(const std::vector<DefinedName>& names);

  /// The entry `name` resolves to among `scopes` (`sheet_names::resolve_by`).
  std::size_t resolve(std::string_view name, NameScope scopes) const;
  /// Sheet scope `scope` first when it is not negative, then workbook scope.
  std::size_t resolve_local_then_book(std::string_view name, std::int32_t scope) const;
  /// Workbook scope, else the lowest sheet scope below `sheet_count` that resolves.
  std::size_t resolve_self_book(std::string_view name, std::size_t sheet_count) const;
  /// Whether an entry in `scopes` matches `name` under the narrow fold (`sheet_names::Fold::kNarrow`).
  bool has_narrow(std::string_view name, NameScope scopes) const;
  /// The first entry in `scopes` that `sheet_names::wide_equal` takes for `name`.
  std::size_t first_wide(std::string_view name, NameScope scopes) const;
  /// Whether writing `name` collides (`sheet_names::write_collides`) with an entry in `scopes`.
  bool collides(std::string_view name, NameScope scopes) const;
  /// Adds `entry` at position `index`, which is past every position already indexed.
  void insert(const DefinedName& entry, std::uint32_t index);

 private:
  struct Key {
    std::int32_t scope;
    std::uint32_t index;
    std::string key;
  };

  std::size_t first_in(const std::vector<Key>& keys, std::int32_t scope, std::string_view key) const;
  std::size_t count_in(const std::vector<Key>& keys, std::int32_t scope, std::string_view key) const;
  bool has_scope(std::int32_t scope) const;
  template <typename Visit>
  bool for_each_scope(NameScope scopes, const Visit& visit) const;

  std::vector<Key> exact_;
  std::vector<Key> fold_;
  std::vector<Key> wide_;
  std::vector<std::int32_t> scopes_;  // distinct ids, ascending
};

class DefinedNameTable {
 public:
  DefinedNameTable() = default;
  /// A copy carries the entries and starts with an unbuilt index.
  DefinedNameTable(const DefinedNameTable& other);
  DefinedNameTable& operator=(const DefinedNameTable& other);
  /// A move takes the entries with their index and leaves `other` empty.
  DefinedNameTable(DefinedNameTable&& other) noexcept;
  DefinedNameTable& operator=(DefinedNameTable&& other) noexcept;
  ~DefinedNameTable();

  const std::vector<DefinedName>& entries() const noexcept { return entries_; }
  std::size_t size() const noexcept { return entries_.size(); }

  /// Runs `fn(entries)` as a key-changing write: the index is stale on entry
  /// and again on return, so a lookup inside `fn` sees no earlier state.
  template <typename Fn>
  decltype(auto) edit(Fn&& fn) {
    const Bump bump(*this);
    return std::forward<Fn>(fn)(entries_);
  }
  /// Appends `entry` as an `edit` would, keeping a built index and the other
  /// entries' parsed bodies.
  void append(DefinedName entry);
  /// Attribute writes: no lookup or body reads them, so the generation stays.
  void set_hidden(std::size_t i, bool hidden) noexcept { entries_[i].hidden = hidden; }
  void set_comment(std::size_t i, std::string comment) noexcept { entries_[i].comment = std::move(comment); }
  /// The body of entry `i`; writing it leaves the index valid and drops the
  /// entry's parsed body.
  std::string& formula(std::size_t i) noexcept {
    forget_body(i);
    return entries_[i].formula;
  }

  /// The index for the current entries, built on first use after a write.
  const DefinedNameIndex& index() const;
  /// Bumped by every `edit`.
  std::uint64_t generation() const noexcept { return generation_; }

  /// Parses a name body into an arena; nullptr when it does not parse.
  using BodyParser = parser::AstNode* (*)(std::string_view body, Arena& arena);
  /// The body of `entry`, one of `entries()`, without its leading `=`, as
  /// `parse` reads it; nullptr when the body is empty or does not parse. Every
  /// caller passes the same `parse`. The first read after a write parses under
  /// the cache lock; later reads take no lock. The tree stays valid until the
  /// next write to the table.
  const parser::AstNode* parsed_body(const DefinedName& entry, BodyParser parse) const;

  /// Lists into `out` the name spellings a parsed body mentions. Every caller passes the same lister.
  using MentionLister = void (*)(const parser::AstNode& root, std::vector<std::string_view>& out);
  /// Positions, ascending and distinct, of every entry whose parsed body `list` reports mentioning a spelling
  /// that `sheet_names::write_collides` with `name`. May hold more: a body rewritten since it was indexed keeps
  /// its old mentions until the map is rebuilt. Bodies come from `parsed_body`, so the caller holds a
  /// `BodyReadScope`. Only write paths look it up, never a recalc.
  std::vector<std::uint32_t> mentioning(std::string_view name, BodyParser parse, MentionLister list) const;
  /// Positions, ascending and distinct, of every entry whose body `parsed_body` reads as nullptr, possibly with
  /// others that parsed since they were indexed. Same contract as `mentioning`.
  std::vector<std::uint32_t> unparsed(BodyParser parse, MentionLister list) const;

  /// Spans a walk that holds trees from `parsed_body`. Writes free those trees,
  /// so they run only while no scope is open (checked in assertion builds).
  class BodyReadScope {
   public:
    explicit BodyReadScope(const DefinedNameTable& table) noexcept;
    ~BodyReadScope();
    BodyReadScope(const BodyReadScope&) = delete;
    BodyReadScope& operator=(const BodyReadScope&) = delete;

   private:
#ifndef NDEBUG
    const DefinedNameTable& table_;
#endif
  };

 private:
  struct Bump {
    explicit Bump(DefinedNameTable& owner) noexcept : table(owner) {
      table.assert_no_body_readers();
      ++table.generation_;
    }
    ~Bump() { ++table.generation_; }
    Bump(const Bump&) = delete;
    Bump& operator=(const Bump&) = delete;
    DefinedNameTable& table;
  };
  /// A body parsed from its own copy of the text, which the tree points into.
  /// Most bodies are a single reference, so the first chunk is small.
  struct ParsedBody {
    std::string text;
    Arena arena{512};
    const parser::AstNode* root = nullptr;
  };
  struct Cache {
    std::mutex mutex;
    std::atomic<std::uint64_t> built{kUnbuilt};
    DefinedNameIndex index;
    // By entry position: `bodies` owns, `published` is what lock-free reads load.
    std::atomic<std::uint64_t> bodies_built{kUnbuilt};
    std::vector<std::unique_ptr<ParsedBody>> bodies;
    std::vector<std::atomic<const ParsedBody*>> published;
#ifndef NDEBUG
    std::atomic<int> body_readers{0};
#endif
  };
  static constexpr std::uint64_t kUnbuilt = ~std::uint64_t{0};

  // Postings by mentioned-spelling key, under the narrow fold and the wide key that `write_collides` compares.
  struct MentionMap {
    std::uint64_t built = kUnbuilt;
    std::unordered_map<std::string, std::vector<std::uint32_t>> fold;
    std::unordered_map<std::string, std::vector<std::uint32_t>> wide;
    std::vector<std::uint32_t> unparsed;
    // Entries to index before the next lookup, and the count re-indexed since the last rebuild.
    std::vector<std::uint32_t> pending;
    std::size_t requeued = 0;
#ifndef NDEBUG
    std::atomic<bool> busy{false};
#endif
  };
  // Asserts that no other thread is inside the map, which only the shared write lock rules out.
  class MentionUse {
   public:
    explicit MentionUse(MentionMap& map) noexcept;
    ~MentionUse();
    MentionUse(const MentionUse&) = delete;
    MentionUse& operator=(const MentionUse&) = delete;

   private:
#ifndef NDEBUG
    MentionMap& map_;
#endif
  };

  void forget_body(std::size_t i) noexcept;
  void requeue_mentions(std::uint64_t before, std::uint32_t position, bool rewritten);
  // Brings the map up to the current entries; the caller holds a `MentionUse`.
  void index_mentions(BodyParser parse, MentionLister list) const;
  // Trees are freed only by exclusive writes, which no walk holding one overlaps.
  void assert_no_body_readers() const noexcept {
#ifndef NDEBUG
    assert(cache_->body_readers.load(std::memory_order_acquire) == 0);
#endif
  }

  std::vector<DefinedName> entries_;
  std::uint64_t generation_ = 0;
  std::unique_ptr<Cache> cache_ = std::make_unique<Cache>();
  std::unique_ptr<MentionMap> mentions_ = std::make_unique<MentionMap>();
};

}  // namespace formulon

#endif  // FORMULON_DEFINED_NAME_TABLE_H_
