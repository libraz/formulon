//
// Implementation of `fold_jp_text`. See `jp_fold.h` for the full mapping
// contract; this file performs a single forward pass over `input`, decoding
// UTF-8 codepoint-by-codepoint and re-encoding each folded result.

#include "eval/jp_fold.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "eval/jp_kana_table.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace eval {
namespace {

// Maps half-width katakana / punctuation U+FF61..U+FF9D to their
// full-width equivalents using the shared `jp_kana_table` lookups.
// Returns 0 for codepoints outside the supported range.
std::uint32_t half_to_full_kana_or_punct(std::uint32_t cp) noexcept {
  if (is_halfwidth_katakana(cp)) {
    return half_to_full_katakana_base(cp);
  }
  return half_to_full_punctuation(cp);
}

// Returns true when `full_cp` is the full-width katakana mapping of a
// half-width base (i.e. it would emerge from `half_to_full_katakana_base`).
// Only those bases can absorb a following ﾞ / ﾟ; punctuation entries
// (。「」、・) and the long-mark ー must not absorb voicing marks.
bool is_voicing_base(std::uint32_t full_cp) {
  return voiced_full_from_base(full_cp) != 0u || semi_voiced_full_from_base(full_cp) != 0u;
}

// Appends the composed voiced / semi-voiced form of `base` when the code point
// at `pos` is ﾞ / ﾟ; `*consumed` is the byte length of that mark.
bool append_composed_voicing(std::string_view input, std::size_t pos, std::uint32_t base, std::string* out,
                             std::size_t* consumed) {
  if (!is_voicing_base(base) || pos >= input.size()) {
    return false;
  }
  const std::uint32_t next = decode_utf8_step(input, pos, consumed);
  std::uint32_t composed = 0u;
  if (next == 0xFF9Eu) {
    composed = voiced_full_from_base(base);
  } else if (next == 0xFF9Fu) {
    composed = semi_voiced_full_from_base(base);
  }
  if (composed == 0u) {
    return false;
  }
  append_utf8_codepoint(*out, composed);
  return true;
}

std::string fold_jp_text_impl(std::string_view input, bool fold_fullwidth_digits, bool fold_halfwidth_kana,
                              bool compose_voicing) {
  std::string out;
  out.reserve(input.size());
  std::size_t i = 0;
  while (i < input.size()) {
    std::size_t n = 0;
    std::uint32_t cp = decode_utf8_step(input, i, &n);

    if (cp >= 0x3041u && cp <= 0x3096u) {
      // Hiragana -> katakana.
      cp += 0x60u;
    } else if (cp >= 0xFF01u && cp <= 0xFF5Eu) {
      // Full-width ASCII -> ASCII; the digits only on request.
      if (fold_fullwidth_digits || fullwidth_digit_to_ascii(cp) == '\0') {
        cp = static_cast<std::uint32_t>(fullwidth_ascii_to_ascii(cp));
      }
    } else if (cp == 0x3000u) {
      cp = ' ';
    } else if (fold_halfwidth_kana && cp >= 0xFF61u && cp <= 0xFF9Du) {
      // Half-width katakana and punctuation, with a following mark composed on request.
      cp = half_to_full_kana_or_punct(cp);
      std::size_t consumed = 0;
      if (compose_voicing && append_composed_voicing(input, i + n, cp, &out, &consumed)) {
        i += n + consumed;
        continue;
      }
    } else if (fold_halfwidth_kana && (cp == 0xFF9Eu || cp == 0xFF9Fu)) {
      // A mark with no base to join becomes the spacing mark U+309B / U+309C.
      cp = cp - 0xFF9Eu + 0x309Bu;
    }
    append_utf8_codepoint(out, cp);
    i += n;
  }
  return out;
}

}  // namespace

std::string fold_jp_text(std::string_view input, bool fold_fullwidth_digits, bool fold_halfwidth_kana) {
  return fold_jp_text_impl(input, fold_fullwidth_digits, fold_halfwidth_kana, /*compose_voicing=*/true);
}

std::string compose_jp_halfwidth_voicing(std::string_view input) {
  std::string out;
  out.reserve(input.size());
  std::size_t i = 0;
  while (i < input.size()) {
    std::size_t n = 0;
    const std::uint32_t cp = decode_utf8_step(input, i, &n);

    // Only a half-width katakana base can absorb a following ﾞ / ﾟ.
    if (is_halfwidth_katakana(cp) && i + n < input.size()) {
      const std::uint32_t base = half_to_full_kana_or_punct(cp);
      std::size_t consumed = 0;
      if (append_composed_voicing(input, i + n, base, &out, &consumed)) {
        i += n + consumed;
        continue;
      }
    }

    // Every other codepoint (including a plain half-width base with no
    // trailing voicing mark) passes through unchanged.
    append_utf8_codepoint(out, cp);
    i += n;
  }
  return out;
}

std::string fold_and_lower_per_code_point(std::string_view input) {
  return strings::to_ascii_lower_owned(fold_jp_text_impl(input, /*fold_fullwidth_digits=*/true,
                                                         /*fold_halfwidth_kana=*/true, /*compose_voicing=*/false));
}

}  // namespace eval
}  // namespace formulon
