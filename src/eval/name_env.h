//
// `NameEnv` is the evaluator's lexical-scope stack for LET bindings (and,
// eventually, LAMBDA parameters). It is a singly-linked list of
// `(name, value, prev)` frames allocated in the caller's `Arena`, read-only
// once built, and lookup is case-insensitive over ASCII letters to match
// Excel's name-matching rules.
//
// The intentional design properties:
//   * Immutable frames: extending the environment produces a new head frame
//     and leaves the tail untouched, so a parent binding never sees a later
//     shadow. This is how `LET(x, 1, x, x+10, x)` returns 11 -- the second
//     `x` binds a new frame whose initialiser reads the outer `x` from the
//     parent chain.
//   * Arena-allocated: every frame lives in the evaluator arena, so the
//     environment's lifetime is bounded by the `evaluate()` call. No manual
//     teardown required.
//   * O(depth) lookup: lookup walks from head to tail. LET depth is
//     practically small (Excel's corpus peaks in the single digits), so this
//     is cheaper than maintaining a hash map and keeps the size budget tight.
//
// Thread safety: `NameEnv` is a stack-local view that is only read on the
// thread currently evaluating a formula. Lookup takes `const NameEnv*`; the
// environment is never mutated after construction. Two sibling LET frames in
// different calc-graph nodes therefore never interact.

#ifndef FORMULON_EVAL_NAME_ENV_H_
#define FORMULON_EVAL_NAME_ENV_H_

#include <cstddef>
#include <string_view>

#include "eval/tail_array.h"
#include "parser/ast.h"
#include "utils/arena.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace eval {

/// Immutable, arena-allocated linked-frame environment.
///
/// Construct the root environment via the default constructor (zero bindings),
/// then grow it with `extend()` for each LET binding. The resulting head can
/// be handed to the evaluator as a pointer; `nullptr` is a valid "no bindings"
/// sentinel that `lookup` understands.
class NameEnv {
 public:
  /// Builds an empty environment (no bindings).
  NameEnv() noexcept = default;

  /// One frame of the environment. The bound value is private: it is read
  /// only through `read_shaped` / `binding_value` (or, for a reference, as the
  /// `Ref` itself through `reference`), so no reader can miss a whole column /
  /// row held unexpanded in `tail_array`.
  class Binding {
   public:
    // `Value`'s default constructor is private; initialise explicitly via
    // `blank()` so this class is default-constructible for placement-new in
    // `Arena::create<Binding>()`.
    Binding() noexcept : value(Value::blank()), deref_cache(Value::blank()) {}
    std::string_view name;
    /// For a binding of a reference, a `Literal` node holding the bound `Ref`, so a reader that dispatches on the
    /// AST sees the reference; null for any other binding.
    const parser::AstNode* expr = nullptr;
    /// Set when the binding represents an "omitted" trailing-optional
    /// LAMBDA parameter slot. ISOMITTED reports TRUE for these and FALSE
    /// for everything else (regular LET / LAMBDA bindings, unbound names).
    bool is_omitted = false;
    /// Set for a parameter a lambda helper (MAP, REDUCE, SCAN, BYROW, BYCOL,
    /// MAKEARRAY) binds for its callback; a one-value read of it lifts.
    bool is_lift_element = false;
    const Binding* prev = nullptr;

    /// The bound `Ref` of a binding of a reference, else null. Its cells are read through `read_shaped`.
    const Value* reference() const noexcept { return value.is_ref() ? &value : nullptr; }

   private:
    friend class NameEnv;
    /// The bound value: a `Ref` for a binding of a reference.
    Value value;
    /// The cells a `Ref` binding read, kept from its first read; the frame is otherwise immutable once linked.
    mutable Value deref_cache;
    /// Set once a `Ref` binding's cells are read into `deref_cache` / `tail_array`.
    mutable bool read_done = false;
    /// Set while a whole-axis read is held in `tail_array` and `deref_cache` has
    /// not been expanded from it yet.
    mutable bool dense_pending = false;
    /// The declared-size array a reference binding read, kept unexpanded.
    mutable const TailArray* tail_array = nullptr;
  };

  /// Returns the binding for `name`, or `nullptr` when the name is not in
  /// scope. Case-insensitive over ASCII letters; non-ASCII bytes compare
  /// verbatim. Walks frames from head to tail so a freshly extended binding
  /// shadows earlier ones with the same name. The bound value is read only
  /// through `read_shaped` / `binding_value`.
  const Binding* lookup(std::string_view name) const noexcept {
    for (const Binding* b = head_; b != nullptr; b = b->prev) {
      if (strings::case_insensitive_eq(b->name, name)) {
        return b;
      }
    }
    return nullptr;
  }

  /// Returns the `Literal` node holding the `Ref` a `name` is bound to, or `nullptr` when the name is unbound or bound
  /// to anything else. Range-aware consumers that dispatch on the AST read the bound name as that reference written
  /// inline. Walks frames head-to-tail so a freshly extended binding shadows earlier ones.
  const parser::AstNode* lookup_ast(std::string_view name) const noexcept {
    for (const Binding* b = head_; b != nullptr; b = b->prev) {
      if (strings::case_insensitive_eq(b->name, name)) {
        return b->expr;
      }
    }
    return nullptr;
  }

  /// Returns `true` when `name` resolves to an "omitted" lambda parameter —
  /// a bracket-prefixed `[name]` slot the caller did not supply. Returns
  /// `false` for both regular bindings and unbound names; ISOMITTED uses
  /// this query to distinguish the two.
  bool lookup_omitted(std::string_view name) const noexcept {
    for (const Binding* b = head_; b != nullptr; b = b->prev) {
      if (strings::case_insensitive_eq(b->name, name)) {
        return b->is_omitted;
      }
    }
    return false;
  }

  /// Returns a new environment with `(name, value)` pushed on top; a `Ref` value binds the name as that reference.
  /// The returned env shares its tail with `*this`; the underlying `Binding` node lives in `arena`. Returns a copy of
  /// `*this` unchanged if arena allocation fails (the caller surfaces the resulting `#NAME?` on lookup).
  NameEnv extend(std::string_view name, Value value, Arena& arena) const noexcept {
    return push_binding(name, value, /*omitted=*/false, arena);
  }

  /// `extend` for a parameter a lambda helper binds for its callback.
  NameEnv extend_lift_element(std::string_view name, Value value, Arena& arena) const noexcept {
    return push_binding(name, value, /*omitted=*/false, arena, /*lift_element=*/true);
  }

  /// Pushes a frame marking `name` as an omitted optional LAMBDA parameter.
  /// The bound value is `Blank` (a safe default if any consumer accidentally
  /// reads through the omitted name); ISOMITTED detects the omitted flag via
  /// `lookup_omitted`.
  NameEnv extend_omitted(std::string_view name, Arena& arena) const noexcept {
    return push_binding(name, Value::blank(), /*omitted=*/true, arena);
  }

  /// Returns the number of bindings currently visible. O(depth); intended
  /// for tests and diagnostics only.
  std::size_t depth() const noexcept {
    std::size_t n = 0;
    for (const Binding* b = head_; b != nullptr; b = b->prev) {
      ++n;
    }
    return n;
  }

 private:
  NameEnv push_binding(std::string_view name, Value value, bool omitted, Arena& arena,
                       bool lift_element = false) const noexcept {
    auto* frame = arena.create<Binding>();
    if (frame == nullptr) {
      return *this;
    }
    // Intern the name so the environment owns the byte storage independently
    // of the AST node that produced it. LET binding names already live in
    // the parser arena for the duration of evaluation, but interning keeps
    // the invariant explicit for future callers (e.g. LAMBDA).
    frame->name = arena.intern(name);
    frame->value = value;
    if (value.is_ref()) {
      frame->expr = parser::make_literal(arena, value);
      if (frame->expr == nullptr) {
        return *this;
      }
    }
    frame->is_omitted = omitted;
    frame->is_lift_element = lift_element;
    frame->prev = head_;
    NameEnv next;
    next.head_ = frame;
    return next;
  }

 public:
  /// Reads `b` keeping a whole column / row at its declared size. A `Ref` binding is read on first use through
  /// `read(ref)` (the `Shaped` dereference of the bound reference) and the result is kept.
  template <typename Read>
  static Shaped read_shaped(const Binding& b, Read&& read) {
    if (!b.value.is_ref()) {
      return Shaped{b.value, nullptr};
    }
    if (!b.read_done) {
      const Shaped s = read(b.value);
      b.read_done = true;
      if (s.tail_array != nullptr) {
        b.tail_array = s.tail_array;
        b.dense_pending = true;
      } else {
        b.deref_cache = s.value;
      }
    }
    Shaped out;
    if (b.tail_array != nullptr) {
      out.tail_array = b.tail_array;
    } else {
      out.value = b.deref_cache;
    }
    return out;
  }

  /// Dense value of `b`: a whole column / row is expanded on the first call and the expansion is kept.
  template <typename Read>
  static Value binding_value(const Binding& b, Arena& arena, Read&& read) {
    const Shaped s = read_shaped(b, read);
    if (s.tail_array == nullptr) {
      return s.value;
    }
    if (b.dense_pending) {
      b.deref_cache = densify(s, arena);
      b.dense_pending = false;
    }
    return b.deref_cache;
  }

 private:
  const Binding* head_ = nullptr;
};

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_NAME_ENV_H_
