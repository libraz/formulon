//
// Implementation of the UTF-8 / UTF-16 helpers declared in `text_ops.h`.
// The UTF-16 offset walker shares `decode_utf8_step` with `utf16_units_in`,
// so malformed input advances one byte and supplementary codepoints count as
// two units in both helpers.

#include "utils/text_ops.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "utils/utf8_length.h"

namespace formulon {
namespace {

enum class MidpointRounding { kDown, kUp };

std::size_t utf16_to_byte_offset_impl(std::string_view text, std::uint32_t units_offset,
                                      MidpointRounding rounding) noexcept {
  if (units_offset == 0) {
    return 0;
  }
  std::uint32_t units = 0;
  std::size_t i = 0;
  while (i < text.size()) {
    std::size_t byte_len = 0;
    const std::uint32_t codepoint = decode_utf8_step(text, i, &byte_len);
    const std::uint32_t unit_len = utf16_width(codepoint);
    const std::uint32_t next_units = units + unit_len;
    if (next_units >= units_offset) {
      // Only a supplementary-codepoint midpoint distinguishes the policies.
      if (rounding == MidpointRounding::kDown && unit_len == 2u && next_units > units_offset) {
        return i;
      }
      return i + byte_len;
    }
    units = next_units;
    i += byte_len;
  }
  return text.size();
}

}  // namespace

std::size_t utf16_to_byte_offset(std::string_view text, std::uint32_t units_offset) noexcept {
  return utf16_to_byte_offset_impl(text, units_offset, MidpointRounding::kUp);
}

std::size_t utf16_to_byte_offset_floor(std::string_view text, std::uint32_t units_offset) noexcept {
  return utf16_to_byte_offset_impl(text, units_offset, MidpointRounding::kDown);
}

std::string utf16_substring(std::string_view text, std::uint32_t start_units, std::uint32_t length_units) {
  if (length_units == 0u) {
    return std::string();
  }
  const std::size_t start_byte = utf16_to_byte_offset_floor(text, start_units);
  // Saturating add on `start_units + length_units` to avoid overflow when the
  // caller passes very large bounds (e.g. a text-length-derived end).
  std::uint32_t end_units = start_units + length_units;
  if (end_units < start_units) {
    end_units = UINT32_MAX;
  }
  const std::size_t end_byte = utf16_to_byte_offset(text, end_units);
  if (end_byte <= start_byte) {
    return std::string();
  }
  return std::string(text.substr(start_byte, end_byte - start_byte));
}

std::uint32_t text_index_length(std::string_view text, TextIndexUnit unit) noexcept {
  if (unit == TextIndexUnit::kUtf16Units) {
    return utf16_units_in(text);
  }
  std::uint32_t count = 0;
  for (std::size_t i = 0; i < text.size(); ++count) {
    std::size_t step = 0;
    decode_utf8_step(text, i, &step);
    i += step;
  }
  return count;
}

std::string_view text_without_trailing_high_surrogate(std::string_view text, TextIndexUnit unit) noexcept {
  const std::size_t n = text.size();
  if (unit == TextIndexUnit::kCodePoints && n >= 3U && static_cast<unsigned char>(text[n - 3U]) == 0xEDu &&
      (static_cast<unsigned char>(text[n - 2U]) & 0xF0u) == 0xA0u) {
    return text.substr(0, n - 3U);
  }
  return text;
}

std::size_t text_index_to_byte_offset(std::string_view text, std::uint32_t index, TextIndexUnit unit) noexcept {
  if (unit == TextIndexUnit::kUtf16Units) {
    return utf16_to_byte_offset(text, index);
  }
  std::size_t i = 0;
  for (std::uint32_t seen = 0; i < text.size() && seen < index; ++seen) {
    std::size_t step = 0;
    decode_utf8_step(text, i, &step);
    i += step;
  }
  return i;
}

std::string text_index_substring(std::string_view text, std::uint32_t start, std::uint32_t length, TextIndexUnit unit) {
  if (unit == TextIndexUnit::kUtf16Units) {
    return utf16_substring(text, start, length);
  }
  const std::size_t begin = text_index_to_byte_offset(text, start, unit);
  const std::size_t end = text_index_to_byte_offset(text.substr(begin), length, unit) + begin;
  return std::string(text.substr(begin, end - begin));
}

void append_utf8_codepoint(std::string& out, std::uint32_t codepoint) {
  if (codepoint > 0x10FFFFu) {
    codepoint = 0xFFFDu;
  }
  if (codepoint < 0x80u) {
    out.push_back(static_cast<char>(codepoint));
  } else if (codepoint < 0x800u) {
    out.push_back(static_cast<char>(0xC0u | (codepoint >> 6)));
    out.push_back(static_cast<char>(0x80u | (codepoint & 0x3Fu)));
  } else if (codepoint < 0x10000u) {
    out.push_back(static_cast<char>(0xE0u | (codepoint >> 12)));
    out.push_back(static_cast<char>(0x80u | ((codepoint >> 6) & 0x3Fu)));
    out.push_back(static_cast<char>(0x80u | (codepoint & 0x3Fu)));
  } else {
    out.push_back(static_cast<char>(0xF0u | (codepoint >> 18)));
    out.push_back(static_cast<char>(0x80u | ((codepoint >> 12) & 0x3Fu)));
    out.push_back(static_cast<char>(0x80u | ((codepoint >> 6) & 0x3Fu)));
    out.push_back(static_cast<char>(0x80u | (codepoint & 0x3Fu)));
  }
}

void append_utf8_scalar(std::string& out, std::uint32_t codepoint) {
  if (codepoint > 0x10FFFFu || (codepoint >= 0xD800u && codepoint <= 0xDFFFu)) {
    return;
  }
  append_utf8_codepoint(out, codepoint);
}

std::string encode_utf8_scalar(std::uint32_t codepoint) {
  std::string out;
  append_utf8_scalar(out, codepoint);
  return out;
}

std::string encode_utf8_codepoint(std::uint32_t codepoint) {
  std::string out;
  append_utf8_codepoint(out, codepoint);
  return out;
}

bool contains_lone_surrogate(std::string_view text) noexcept {
  // 0xED is only ever a lead byte, so a match cannot start inside another sequence.
  for (std::size_t i = 0; i + 1U < text.size(); ++i) {
    if (static_cast<unsigned char>(text[i]) == 0xEDu && (static_cast<unsigned char>(text[i + 1U]) & 0xE0u) == 0xA0u) {
      return true;
    }
  }
  return false;
}

void replace_lone_surrogates_with_space(std::string& text) {
  std::size_t out = 0;
  for (std::size_t i = 0; i < text.size(); ++out) {
    const bool lone = static_cast<unsigned char>(text[i]) == 0xEDu && i + 2U < text.size() &&
                      (static_cast<unsigned char>(text[i + 1U]) & 0xE0u) == 0xA0u;
    text[out] = lone ? ' ' : text[i];
    i += lone ? 3U : 1U;
  }
  text.resize(out);
}

std::uint32_t decode_utf8_step(std::string_view text, std::size_t i, std::size_t* out_bytes) noexcept {
  // Pre-bounds check: callers (e.g. the byte-mode wildcard matcher) may
  // probe positions past the end. Returning U+FFFD with a zero-byte
  // advance preserves the original `criteria.cpp` contract; the other
  // sites guarantee `i < text.size()` so the branch is dead-code there
  // and folds out at -O2.
  if (i >= text.size()) {
    *out_bytes = 0;
    return 0xFFFDu;
  }
  const auto lead = static_cast<unsigned char>(text[i]);
  if ((lead & 0x80u) == 0x00u) {
    *out_bytes = 1;
    return lead;
  }
  std::size_t need = 0;
  std::uint32_t value = 0;
  if ((lead & 0xE0u) == 0xC0u) {
    need = 1;
    value = lead & 0x1Fu;
  } else if ((lead & 0xF0u) == 0xE0u) {
    need = 2;
    value = lead & 0x0Fu;
  } else if ((lead & 0xF8u) == 0xF0u) {
    need = 3;
    value = lead & 0x07u;
  } else {
    // Malformed leading byte (continuation byte or 5+ byte form):
    // replacement codepoint, advance one byte.
    *out_bytes = 1;
    return 0xFFFDu;
  }
  if (i + need >= text.size()) {
    // Truncated multi-byte sequence: replacement codepoint, advance one.
    *out_bytes = 1;
    return 0xFFFDu;
  }
  for (std::size_t k = 0; k < need; ++k) {
    const auto ck = static_cast<unsigned char>(text[i + 1 + k]);
    if ((ck & 0xC0u) != 0x80u) {
      *out_bytes = 1;
      return 0xFFFDu;
    }
    value = (value << 6) | (ck & 0x3Fu);
  }
  *out_bytes = need + 1;
  return value;
}

Utf8DecodeResult decode_first_utf8_codepoint(std::string_view text) noexcept {
  if (text.empty()) {
    return {false, 0u, 0u};
  }
  const auto c0 = static_cast<unsigned char>(text[0]);
  if (c0 < 0x80u) {
    return {true, static_cast<std::uint32_t>(c0), 1u};
  }
  std::size_t need = 0;
  std::uint32_t value = 0;
  std::uint32_t minimum = 0;
  if (c0 >= 0xC2u && c0 <= 0xDFu) {
    need = 1;
    value = c0 & 0x1Fu;
    minimum = 0x80u;
  } else if (c0 >= 0xE0u && c0 <= 0xEFu) {
    need = 2;
    value = c0 & 0x0Fu;
    minimum = 0x800u;
  } else if (c0 >= 0xF0u && c0 <= 0xF4u) {
    need = 3;
    value = c0 & 0x07u;
    minimum = 0x10000u;
  } else {
    return {false, 0u, 0u};
  }
  if (text.size() < need + 1) {
    return {false, 0u, 0u};
  }
  for (std::size_t k = 0; k < need; ++k) {
    const auto ck = static_cast<unsigned char>(text[k + 1]);
    if ((ck & 0xC0u) != 0x80u) {
      return {false, 0u, 0u};
    }
    value = (value << 6) | (ck & 0x3Fu);
  }
  // Rejects overlong forms, surrogates and code points past U+10FFFF (leads E0 / ED / F0 / F4).
  if (value < minimum || value > 0x10FFFFu || (value >= 0xD800u && value <= 0xDFFFu)) {
    return {false, 0u, 0u};
  }
  return {true, value, need + 1};
}

}  // namespace formulon
