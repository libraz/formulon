// Error construction shared by the host token store and the posted values it owns.

#ifndef FORMULON_EVAL_HOST_TOKEN_ERROR_H_
#define FORMULON_EVAL_HOST_TOKEN_ERROR_H_

#include "utils/error.h"

namespace formulon {
namespace eval {
namespace detail {

inline Error token_error(FormulonErrorCode code, const char* message) {
  return make_error(code, message, "context=host_token");
}

}  // namespace detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_HOST_TOKEN_ERROR_H_
