#include "io/num_fmt_astral.h"

#include <cstddef>
#include <cstdint>
#include <optional>

#include "utils/text_ops.h"

namespace formulon::io {
namespace {

constexpr std::uint32_t kHighFirst = 0xD800U;
constexpr std::uint32_t kLowFirst = 0xDC00U;
constexpr std::uint32_t kSurrogateEnd = 0xE000U;
constexpr std::uint32_t kAstralFirst = 0x10000U;

// The surrogate unit held in its 3-byte form at `i` (ED A0..BF 80..BF).
std::optional<std::uint32_t> SurrogateAt(std::string_view s, std::size_t i) {
  if (i + 3U > s.size()) {
    return std::nullopt;
  }
  const auto b0 = static_cast<unsigned char>(s[i]);
  const auto b1 = static_cast<unsigned char>(s[i + 1U]);
  const auto b2 = static_cast<unsigned char>(s[i + 2U]);
  if (b0 != 0xEDU || b1 < 0xA0U || b1 > 0xBFU || b2 < 0x80U || b2 > 0xBFU) {
    return std::nullopt;
  }
  return 0xD000U | ((b1 & 0x3FU) << 6U) | (b2 & 0x3FU);
}

int HexDigit(char c) {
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

// The unit of an `_xHHHH_` escape at `i`.
std::optional<std::uint32_t> EscapeAt(std::string_view s, std::size_t i) {
  if (i + 7U > s.size() || s[i] != '_' || s[i + 1U] != 'x' || s[i + 6U] != '_') {
    return std::nullopt;
  }
  std::uint32_t unit = 0;
  for (std::size_t k = 2; k < 6U; ++k) {
    const int d = HexDigit(s[i + k]);
    if (d < 0) {
      return std::nullopt;
    }
    unit = (unit << 4U) | static_cast<std::uint32_t>(d);
  }
  return unit;
}

void AppendEscape(std::string& out, std::uint32_t unit) {
  static constexpr char kHex[] = "0123456789abcdef";
  out += "_x";
  for (int shift = 12; shift >= 0; shift -= 4) {
    out += kHex[(unit >> static_cast<unsigned>(shift)) & 0xFU];
  }
  out += '_';
}

}  // namespace

std::string decode_format_code_surrogates(std::string_view text) {
  std::string out;
  out.reserve(text.size());
  std::size_t i = 0;
  while (i < text.size()) {
    const std::optional<std::uint32_t> unit = EscapeAt(text, i);
    if (unit && *unit >= kHighFirst && *unit < kSurrogateEnd) {
      append_utf8_codepoint(out, *unit);
      i += 7U;
    } else if (unit && *unit == 0x5FU) {
      // `_x005F_` escapes the underscore of the escape after it; both stay as written.
      out.append(text.substr(i, 7U));
      i += 7U;
      if (EscapeAt(text, i - 1U)) {
        out.append(text.substr(i, 6U));
        i += 6U;
      }
    } else {
      out += text[i];
      ++i;
    }
  }
  return out;
}

std::string join_escaped_astrals(std::string_view code) {
  std::string out;
  out.reserve(code.size());
  bool quoted = false;
  std::size_t i = 0;
  while (i < code.size()) {
    if (!quoted && code[i] == '\\' && i + 1U < code.size()) {
      const std::optional<std::uint32_t> hi = SurrogateAt(code, i + 1U);
      const std::optional<std::uint32_t> lo =
          i + 8U <= code.size() && code[i + 4U] == '\\' ? SurrogateAt(code, i + 5U) : std::nullopt;
      if (hi && lo && *hi < kLowFirst && *lo >= kLowFirst) {
        out += '\\';
        append_utf8_scalar(out, kAstralFirst + ((*hi - kHighFirst) << 10U) + (*lo - kLowFirst));
        i += 8U;
        continue;
      }
      // An escape takes the next byte with it, so `\\` never starts another one.
      out.append(code.substr(i, 2U));
      i += 2U;
      continue;
    }
    quoted = quoted != (code[i] == '"');
    out += code[i];
    ++i;
  }
  return out;
}

std::string split_escaped_astrals(std::string_view code) {
  std::string out;
  out.reserve(code.size() + 4U);
  bool quoted = false;
  std::size_t i = 0;
  while (i < code.size()) {
    if (!quoted && code[i] == '\\' && i + 1U < code.size()) {
      std::size_t len = 0;
      const std::uint32_t cp = decode_utf8_step(code, i + 1U, &len);
      if (cp >= kAstralFirst && len == 4U) {
        const std::uint32_t v = cp - kAstralFirst;
        out += '\\';
        append_utf8_codepoint(out, kHighFirst + (v >> 10U));
        out += '\\';
        append_utf8_codepoint(out, kLowFirst + (v & 0x3FFU));
        i += 5U;
        continue;
      }
      out.append(code.substr(i, 2U));
      i += 2U;
      continue;
    }
    quoted = quoted != (code[i] == '"');
    out += code[i];
    ++i;
  }
  return out;
}

std::string xlsx_format_code_text(std::string_view code) {
  const std::string split = split_escaped_astrals(code);
  std::string out;
  out.reserve(split.size() + 8U);
  std::size_t i = 0;
  while (i < split.size()) {
    if (const std::optional<std::uint32_t> unit = SurrogateAt(split, i)) {
      AppendEscape(out, *unit);
      i += 3U;
    } else {
      out += split[i];
      ++i;
    }
  }
  return out;
}

}  // namespace formulon::io
