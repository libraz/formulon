#include "utils/formula_text.h"

#include <cstddef>
#include <string>
#include <string_view>

namespace formulon {

bool is_quoted_text_literal(std::string_view source) {
  if (source.size() < 2U || source.front() != '"' || source.back() != '"') {
    return false;
  }
  for (std::size_t i = 1; i + 1 < source.size(); ++i) {
    if (source[i] == '"') {
      if (i + 2 >= source.size() || source[i + 1] != '"') {
        return false;
      }
      ++i;
    }
  }
  return true;
}

std::string unquote_text_literal(std::string_view source) {
  std::string out;
  out.reserve(source.size() - 2);
  for (std::size_t i = 1; i + 1 < source.size(); ++i) {
    out.push_back(source[i]);
    if (source[i] == '"') {
      ++i;
    }
  }
  return out;
}

}  // namespace formulon
