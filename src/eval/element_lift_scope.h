//
// The per-thread mark of whether a GROUPBY / PIVOTBY function computed its
// group's value element by element. An operator over an array operand, a
// function lifted over an array in a one-value parameter, and ROW / COLUMN
// over a deep reference note a lift while a group's function runs, as does a
// one-value read of a form that lifts (`lift_form.h`); the group's value, when
// it is an array, is then marked computed.
// The mark spans nested calls, so it is thread state the producers write
// rather than something each function would have to hand back.
//
// Scopes: each group's function call (`ScopedElementLift`), one top-level
// formula evaluation, one defined name's body and one named LAMBDA's body
// (`ScopedElementLiftIsolation`).
// INDEX alone takes a lift back out (`take_element_lift`).

#ifndef FORMULON_EVAL_ELEMENT_LIFT_SCOPE_H_
#define FORMULON_EVAL_ELEMENT_LIFT_SCOPE_H_

namespace formulon::eval {
namespace detail {

inline thread_local bool g_element_lifted = false;
inline thread_local int g_element_lift_depth = 0;

}  // namespace detail

/// True inside a group's function call, the only place a lift is recorded.
inline bool element_lift_active() noexcept {
  return detail::g_element_lift_depth > 0;
}

/// Notes an element-wise lift; recorded only inside a group's function call.
inline void note_element_lift() noexcept {
  if (element_lift_active()) {
    detail::g_element_lifted = true;
  }
}

/// The lift mark so far, cleared.
inline bool take_element_lift() noexcept {
  const bool lifted = detail::g_element_lifted;
  detail::g_element_lifted = false;
  return lifted;
}

/// Sets the lift mark to `lifted`.
inline void put_element_lift(bool lifted) noexcept {
  detail::g_element_lifted = lifted;
}

/// One group's function call: starts unlifted, and on exit leaves the
/// enclosing mark set when either it or this call lifted.
class ScopedElementLift {
 public:
  ScopedElementLift() noexcept : previous_(take_element_lift()) { ++detail::g_element_lift_depth; }
  ~ScopedElementLift() noexcept {
    --detail::g_element_lift_depth;
    detail::g_element_lifted = previous_ || detail::g_element_lifted;
  }

  ScopedElementLift(const ScopedElementLift&) = delete;
  ScopedElementLift& operator=(const ScopedElementLift&) = delete;
  ScopedElementLift(ScopedElementLift&&) = delete;
  ScopedElementLift& operator=(ScopedElementLift&&) = delete;

  /// True when the call lifted so far.
  bool lifted() const noexcept { return detail::g_element_lifted; }

 private:
  bool previous_;
};

/// An evaluation with its own context: a top-level formula, a defined
/// name's body or a named LAMBDA's body. Lifts inside it never reach the
/// enclosing mark. An inactive scope changes nothing.
class ScopedElementLiftIsolation {
 public:
  explicit ScopedElementLiftIsolation(bool active = true) noexcept
      : active_(active), lifted_(active && take_element_lift()), depth_(detail::g_element_lift_depth) {
    if (active_) {
      detail::g_element_lift_depth = 0;
    }
  }
  ~ScopedElementLiftIsolation() noexcept {
    if (active_) {
      detail::g_element_lifted = lifted_;
      detail::g_element_lift_depth = depth_;
    }
  }

  ScopedElementLiftIsolation(const ScopedElementLiftIsolation&) = delete;
  ScopedElementLiftIsolation& operator=(const ScopedElementLiftIsolation&) = delete;
  ScopedElementLiftIsolation(ScopedElementLiftIsolation&&) = delete;
  ScopedElementLiftIsolation& operator=(ScopedElementLiftIsolation&&) = delete;

 private:
  bool active_;
  bool lifted_;
  int depth_;
};

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_ELEMENT_LIFT_SCOPE_H_
