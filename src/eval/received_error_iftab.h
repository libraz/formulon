// The iftab stamp a received `#VALUE!` takes when a function reads it, from
// the measured (function, argument position) table.

#ifndef FORMULON_EVAL_RECEIVED_ERROR_IFTAB_H_
#define FORMULON_EVAL_RECEIVED_ERROR_IFTAB_H_

#include <cstdint>
#include <optional>
#include <string_view>

namespace formulon::eval {

/// The iftab a received `#VALUE!` takes when function `name` (canonical, no
/// storage prefix) reads it at 1-based `argpos`: through a reference, as the
/// measured table says; as a computed value, the function's own id. 0 when it
/// takes none; nullopt when the function returns it as a plain error.
std::optional<std::uint32_t> received_error_iftab(std::string_view name, std::uint32_t argpos, bool by_reference);

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_RECEIVED_ERROR_IFTAB_H_
