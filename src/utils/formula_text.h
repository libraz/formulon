// Normalises stored formula text into the bare expression the parser expects,
// and recognises a formula that is one text literal.
//
// Stored formula text may or may not carry a leading `=` depending on who
// wrote it (entry, the OOXML / XLSB readers, the C API). Every path that
// re-parses stored text strips it through this one helper so the readers,
// writers and evaluator cannot drift.

#ifndef FORMULON_UTILS_FORMULA_TEXT_H_
#define FORMULON_UTILS_FORMULA_TEXT_H_

#include <cstddef>
#include <string>
#include <string_view>

namespace formulon {

/// Returns `s` with a single leading '=' removed, if present.
///
/// One-shot by design: `==1` is a parse error in Excel too, so it must reach
/// the parser as `=1` rather than be coerced. An empty string is returned
/// unchanged.
inline std::string_view strip_formula_prefix(std::string_view s) noexcept {
  if (!s.empty() && s.front() == '=') {
    s.remove_prefix(1);
  }
  return s;
}

/// Number of leading bytes `strip_formula_prefix` removes (0 or 1).
inline std::size_t formula_prefix_len(std::string_view s) noexcept {
  return s.size() - strip_formula_prefix(s).size();
}

/// True when `source` is one quoted text literal: it opens and closes with `"`
/// and every quote between is half of a `""` pair. `"a"&"b"` is a formula.
bool is_quoted_text_literal(std::string_view source);

/// The text a quoted text literal stands for: the outer quotes dropped and each `""` read as one `"`.
/// Precondition: `is_quoted_text_literal(source)`.
std::string unquote_text_literal(std::string_view source);

}  // namespace formulon

#endif  // FORMULON_UTILS_FORMULA_TEXT_H_
