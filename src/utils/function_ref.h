// A non-owning reference to a callable: a function pointer and the callable's address.
//
// It is the parameter type of a callback that is only called during the call. A callback that is stored or returned
// takes `std::function`, whose copy and destroy code each distinct callable adds to the binary.

#ifndef FORMULON_UTILS_FUNCTION_REF_H_
#define FORMULON_UTILS_FUNCTION_REF_H_

#include <cstddef>
#include <memory>
#include <type_traits>
#include <utility>

namespace formulon {

template <typename Signature>
class FunctionRef;

/// Refers to a named callable, which must outlive the reference; a temporary one is refused at compile time. A
/// default-made or `nullptr` reference is empty and must not be called.
template <typename Result, typename... Args>
class FunctionRef<Result(Args...)> {
 public:
  FunctionRef() noexcept = default;
  FunctionRef(std::nullptr_t) noexcept {}  // NOLINT(google-explicit-constructor)

  template <typename Callable,
            std::enable_if_t<!std::is_same_v<std::remove_cv_t<Callable>, FunctionRef>, std::nullptr_t> = nullptr>
  FunctionRef(Callable& callable) noexcept  // NOLINT(google-explicit-constructor)
      : context_(const_cast<void*>(static_cast<const void*>(std::addressof(callable)))), call_(&call<Callable>) {}

  template <typename Callable,
            std::enable_if_t<!std::is_same_v<std::remove_cv_t<Callable>, FunctionRef>, std::nullptr_t> = nullptr>
  FunctionRef(const Callable&& callable) = delete;

  explicit operator bool() const noexcept { return call_ != nullptr; }

  Result operator()(Args... args) const { return call_(context_, std::forward<Args>(args)...); }

 private:
  template <typename Callable>
  static Result call(void* context, Args... args) {
    return (*static_cast<Callable*>(context))(std::forward<Args>(args)...);
  }

  void* context_ = nullptr;
  Result (*call_)(void* context, Args... args) = nullptr;
};

}  // namespace formulon

#endif  // FORMULON_UTILS_FUNCTION_REF_H_
