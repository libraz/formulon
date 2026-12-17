//
// ASCII-only string utilities shared across the Formulon engine.
//
// The helpers in this header deliberately avoid locale-aware case folding and
// Unicode normalisation. Those concerns belong to the text layer (see the
// `text/` module); the primitives below are a small, dependency-free toolkit
// suitable for parser, tokenizer and internal diagnostics work where all
// inputs are guaranteed to be 7-bit ASCII or treated as opaque bytes.

#ifndef FORMULON_UTILS_STRINGS_H_
#define FORMULON_UTILS_STRINGS_H_

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

namespace formulon {
namespace strings {

/// Returns true if `c` is one of the six ASCII whitespace characters
/// recognised by the trim helpers: space, tab, CR, LF, vertical tab, form
/// feed.
constexpr bool is_ascii_space(char c) noexcept {
  return c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == '\v' || c == '\f';
}

/// Returns `input` with leading ASCII whitespace removed.
inline std::string_view ltrim(std::string_view input) noexcept {
  std::size_t start = 0;
  while (start < input.size() && is_ascii_space(input[start])) {
    ++start;
  }
  return input.substr(start);
}

/// Returns `input` with trailing ASCII whitespace removed.
inline std::string_view rtrim(std::string_view input) noexcept {
  std::size_t end = input.size();
  while (end > 0 && is_ascii_space(input[end - 1])) {
    --end;
  }
  return input.substr(0, end);
}

/// Returns `input` with leading and trailing ASCII whitespace removed.
inline std::string_view trim(std::string_view input) noexcept {
  return rtrim(ltrim(input));
}

/// Returns `input` with leading and trailing spaces and tabs removed; other
/// whitespace is kept.
inline std::string_view trim_blanks(std::string_view input) noexcept {
  const std::size_t start = input.find_first_not_of(" \t");
  if (start == std::string_view::npos) {
    return std::string_view();
  }
  return input.substr(start, input.find_last_not_of(" \t") - start + 1);
}

/// Returns `input` with leading U+0020 removed; other whitespace is kept.
inline std::string_view ltrim_spaces(std::string_view input) noexcept {
  const std::size_t start = input.find_first_not_of(' ');
  return start == std::string_view::npos ? std::string_view() : input.substr(start);
}

/// Returns `input` with trailing U+0020 removed; other whitespace is kept.
inline std::string_view rtrim_spaces(std::string_view input) noexcept {
  const std::size_t last = input.find_last_not_of(' ');
  return last == std::string_view::npos ? std::string_view() : input.substr(0, last + 1);
}

/// Returns `input` with leading and trailing U+0020 removed; other whitespace
/// is kept.
inline std::string_view trim_spaces(std::string_view input) noexcept {
  return ltrim_spaces(rtrim_spaces(input));
}

/// Uppercase ASCII hexadecimal digit for the low nibble of `n`.
constexpr char hex_digit_upper(unsigned n) noexcept {
  return "0123456789ABCDEF"[n & 0x0FU];
}

/// Value of an ASCII hexadecimal digit (either case), or -1 for any other byte.
constexpr int hex_digit_value(char c) noexcept {
  if (c >= '0' && c <= '9') {
    return c - '0';
  }
  if (c >= 'a' && c <= 'f') {
    return c - 'a' + 10;
  }
  if (c >= 'A' && c <= 'F') {
    return c - 'A' + 10;
  }
  return -1;
}

/// Returns true if `c` is an ASCII decimal digit.
constexpr bool is_ascii_digit(char c) noexcept {
  return c >= '0' && c <= '9';
}

/// Returns true if `text` holds a C0 control byte (U+0000..U+001F).
constexpr bool has_ascii_control(std::string_view text) noexcept {
  for (const char c : text) {
    if (static_cast<unsigned char>(c) < 0x20U) {
      return true;
    }
  }
  return false;
}

/// Returns true if `c` is an ASCII letter.
constexpr bool is_ascii_alpha(char c) noexcept {
  return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
}

/// Returns the ASCII lowercase form of `c`, or `c` unchanged for non-letters.
constexpr char ascii_to_lower(char c) noexcept {
  return (c >= 'A' && c <= 'Z') ? static_cast<char>(c + ('a' - 'A')) : c;
}

/// Returns the ASCII uppercase form of `c`, or `c` unchanged for non-letters.
constexpr char ascii_to_upper(char c) noexcept {
  return (c >= 'a' && c <= 'z') ? static_cast<char>(c - ('a' - 'A')) : c;
}

/// Byte loop behind `case_insensitive_eq`; both ranges hold `n` bytes.
bool case_insensitive_eq_bytes(const char* a, const char* b, std::size_t n) noexcept;

/// Case-insensitive equality over the ASCII letters only. Any byte with the
/// high bit set (for example, the leading byte of a UTF-8 multibyte sequence)
/// is compared verbatim, so `"straße" != "STRASSE"` and
/// `"\xe3\x81\x82" == "\xe3\x81\x82"`.
inline bool case_insensitive_eq(std::string_view a, std::string_view b) noexcept {
  if (a.size() != b.size()) {
    return false;
  }
  return case_insensitive_eq_bytes(a.data(), b.data(), a.size());
}

/// Lexicographic ASCII-case-insensitive comparison.
///
/// Returns a negative value when `a` sorts before `b`, zero when they are
/// equal under `case_insensitive_eq`, and a positive value otherwise.
/// Byte-by-byte: each byte is lowered via `ascii_to_lower` before compare;
/// non-ASCII bytes (high bit set) compare verbatim, matching the equality
/// helper above. Shorter prefixes sort before longer continuations.
constexpr int case_insensitive_compare(std::string_view a, std::string_view b) noexcept {
  const std::size_t n = a.size() < b.size() ? a.size() : b.size();
  for (std::size_t i = 0; i < n; ++i) {
    const unsigned char ca = static_cast<unsigned char>(ascii_to_lower(a[i]));
    const unsigned char cb = static_cast<unsigned char>(ascii_to_lower(b[i]));
    if (ca != cb) {
      return ca < cb ? -1 : 1;
    }
  }
  if (a.size() == b.size()) {
    return 0;
  }
  return a.size() < b.size() ? -1 : 1;
}

/// Returns a lowercase copy of `input` using `ascii_to_lower` byte by byte.
/// Non-ASCII bytes are preserved exactly.
inline std::string to_ascii_lower(std::string_view input) {
  std::string out;
  out.resize(input.size());
  for (std::size_t i = 0; i < input.size(); ++i) {
    out[i] = ascii_to_lower(input[i]);
  }
  return out;
}

/// Lowercases an owned string in place, reusing a normalization result's buffer.
inline std::string to_ascii_lower_owned(std::string input) {
  for (char& byte : input) {
    byte = ascii_to_lower(byte);
  }
  return input;
}

/// Returns an uppercase copy of `input` using `ascii_to_upper` byte by byte.
/// Non-ASCII bytes are preserved exactly.
inline std::string to_ascii_upper(std::string_view input) {
  std::string out;
  out.resize(input.size());
  for (std::size_t i = 0; i < input.size(); ++i) {
    out[i] = ascii_to_upper(input[i]);
  }
  return out;
}

/// Returns true iff `haystack` begins with `prefix`.
inline bool starts_with(std::string_view haystack, std::string_view prefix) noexcept {
  if (prefix.size() > haystack.size()) {
    return false;
  }
  return haystack.compare(0, prefix.size(), prefix) == 0;
}

/// Returns true iff `haystack` begins with `prefix`, comparing ASCII letters
/// case-insensitively.
inline bool case_insensitive_starts_with(std::string_view haystack, std::string_view prefix) noexcept {
  if (prefix.size() > haystack.size()) {
    return false;
  }
  return case_insensitive_eq(haystack.substr(0, prefix.size()), prefix);
}

/// Returns true iff `haystack` ends with `suffix`, comparing ASCII letters
/// case-insensitively.
inline bool case_insensitive_ends_with(std::string_view haystack, std::string_view suffix) noexcept {
  if (suffix.size() > haystack.size()) {
    return false;
  }
  return case_insensitive_eq(haystack.substr(haystack.size() - suffix.size()), suffix);
}

/// Returns true iff `haystack` ends with `suffix`.
inline bool ends_with(std::string_view haystack, std::string_view suffix) noexcept {
  if (suffix.size() > haystack.size()) {
    return false;
  }
  return haystack.compare(haystack.size() - suffix.size(), suffix.size(), suffix) == 0;
}

/// Returns true iff `haystack` contains `needle` anywhere, comparing ASCII
/// letters case-insensitively (same fold as `case_insensitive_eq`).
inline bool case_insensitive_contains(std::string_view haystack, std::string_view needle) noexcept {
  if (needle.empty()) {
    return true;
  }
  if (needle.size() > haystack.size()) {
    return false;
  }
  const std::size_t last_start = haystack.size() - needle.size();
  const char first = ascii_to_lower(needle.front());
  const std::string_view rest = needle.substr(1);
  for (std::size_t start = 0; start <= last_start; ++start) {
    if (ascii_to_lower(haystack[start]) != first) {
      continue;
    }
    if (case_insensitive_eq(haystack.substr(start + 1, rest.size()), rest)) {
      return true;
    }
  }
  return false;
}

}  // namespace strings
}  // namespace formulon

#endif  // FORMULON_UTILS_STRINGS_H_
