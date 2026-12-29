//
// Implementation of the width-conversion text built-ins: ASC (full-width
// to half-width) and JIS / DBCS (half-width to full-width). Both functions
// coerce their single argument through `coerce_to_text`, walk the UTF-8
// byte sequence codepoint by codepoint, and emit the translated text into
// the caller's arena.
//
// ASC maps:
//   * U+FF01..U+FF5E (full-width ASCII) -> U+0021..U+007E via `cp - 0xFEE0`.
//   * U+3000 (ideographic space) -> U+0020.
//   * U+30A1..U+30FC (full-width katakana) -> half-width equivalents from
//     `kKatakanaFullToHalf`. Voiced / semi-voiced forms emit two codepoints
//     (a base katakana plus U+FF9E dakuten or U+FF9F handakuten); the
//     remaining katakana emit a single codepoint. Archaic katakana that
//     have no half-width mapping (ヮ, ヰ, ヱ, ヵ, ヶ, ヷ, ヸ, ヹ, ヺ) pass
//     through unchanged.
//   * All other codepoints (hiragana, kanji, Latin letters with accents,
//     emoji, ...) pass through verbatim.
//
// JIS (aliased as DBCS) is the inverse:
//   * U+0020 (ASCII space) -> U+3000.
//   * U+0021..U+007E (ASCII printable) -> U+FF01..U+FF5E via `cp + 0xFEE0`.
//   * U+FF66..U+FF9D (half-width katakana) -> the corresponding full-width
//     base from `eval/jp_kana_table.h`. When the next codepoint is U+FF9E or
//     U+FF9F and the base accepts a dakuten / handakuten, the two are
//     combined into a single voiced / semi-voiced full-width katakana.
//   * Specific half-width punctuation (U+FF61..U+FF65) -> full-width
//     equivalents (U+3002, U+300C, U+300D, U+3001, U+30FB).
//   * Lone U+FF9E / U+FF9F (not preceded by a compatible base) -> the
//     spacing voiced / semi-voiced sound marks (U+309B / U+309C).
//   * All other codepoints pass through verbatim.
//
// JIS and DBCS share one implementation - they differ only in registered
// name.

#include "eval/builtins/text_width.h"

#include <array>
#include <cstdint>
#include <string>
#include <string_view>

#include "eval/builtins/registration_helpers.h"
#include "eval/builtins/text_detail.h"
#include "eval/coerce.h"
#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/jp_fold.h"
#include "eval/jp_kana_table.h"
#include "excel_locale.h"
#include "utils/arena.h"
#include "utils/text_ops.h"
#include "value.h"

namespace formulon {
namespace eval {
namespace {

// --- Full-width katakana -> half-width mapping --------------------------
//
// Indexed by `codepoint - 0x30A1`. `second == 0` means "emit `first`
// alone"; a non-zero `second` means "emit `first` then `second`" (used for
// voiced / semi-voiced katakana that decompose into a base + combining
// mark). A zero `first` means "no mapping; pass the original codepoint
// through unchanged" (used for archaic katakana: ヮ, ヰ, ヱ, ヵ, ヶ, ヷ,
// ヸ, ヹ, ヺ). Table is 92 entries covering U+30A1..U+30FC.
struct KatakanaMap {
  std::uint16_t first;
  std::uint16_t second;
};

constexpr std::uint16_t kDakuten = 0xFF9E;
constexpr std::uint16_t kHandakuten = 0xFF9F;

constexpr std::array<KatakanaMap, 92> kKatakanaFullToHalf = {{
    {0xFF67, 0},            // U+30A1 ァ
    {0xFF71, 0},            // U+30A2 ア
    {0xFF68, 0},            // U+30A3 ィ
    {0xFF72, 0},            // U+30A4 イ
    {0xFF69, 0},            // U+30A5 ゥ
    {0xFF73, 0},            // U+30A6 ウ
    {0xFF6A, 0},            // U+30A7 ェ
    {0xFF74, 0},            // U+30A8 エ
    {0xFF6B, 0},            // U+30A9 ォ
    {0xFF75, 0},            // U+30AA オ
    {0xFF76, 0},            // U+30AB カ
    {0xFF76, kDakuten},     // U+30AC ガ
    {0xFF77, 0},            // U+30AD キ
    {0xFF77, kDakuten},     // U+30AE ギ
    {0xFF78, 0},            // U+30AF ク
    {0xFF78, kDakuten},     // U+30B0 グ
    {0xFF79, 0},            // U+30B1 ケ
    {0xFF79, kDakuten},     // U+30B2 ゲ
    {0xFF7A, 0},            // U+30B3 コ
    {0xFF7A, kDakuten},     // U+30B4 ゴ
    {0xFF7B, 0},            // U+30B5 サ
    {0xFF7B, kDakuten},     // U+30B6 ザ
    {0xFF7C, 0},            // U+30B7 シ
    {0xFF7C, kDakuten},     // U+30B8 ジ
    {0xFF7D, 0},            // U+30B9 ス
    {0xFF7D, kDakuten},     // U+30BA ズ
    {0xFF7E, 0},            // U+30BB セ
    {0xFF7E, kDakuten},     // U+30BC ゼ
    {0xFF7F, 0},            // U+30BD ソ
    {0xFF7F, kDakuten},     // U+30BE ゾ
    {0xFF80, 0},            // U+30BF タ
    {0xFF80, kDakuten},     // U+30C0 ダ
    {0xFF81, 0},            // U+30C1 チ
    {0xFF81, kDakuten},     // U+30C2 ヂ
    {0xFF6F, 0},            // U+30C3 ッ (small tsu)
    {0xFF82, 0},            // U+30C4 ツ
    {0xFF82, kDakuten},     // U+30C5 ヅ
    {0xFF83, 0},            // U+30C6 テ
    {0xFF83, kDakuten},     // U+30C7 デ
    {0xFF84, 0},            // U+30C8 ト
    {0xFF84, kDakuten},     // U+30C9 ド
    {0xFF85, 0},            // U+30CA ナ
    {0xFF86, 0},            // U+30CB ニ
    {0xFF87, 0},            // U+30CC ヌ
    {0xFF88, 0},            // U+30CD ネ
    {0xFF89, 0},            // U+30CE ノ
    {0xFF8A, 0},            // U+30CF ハ
    {0xFF8A, kDakuten},     // U+30D0 バ
    {0xFF8A, kHandakuten},  // U+30D1 パ
    {0xFF8B, 0},            // U+30D2 ヒ
    {0xFF8B, kDakuten},     // U+30D3 ビ
    {0xFF8B, kHandakuten},  // U+30D4 ピ
    {0xFF8C, 0},            // U+30D5 フ
    {0xFF8C, kDakuten},     // U+30D6 ブ
    {0xFF8C, kHandakuten},  // U+30D7 プ
    {0xFF8D, 0},            // U+30D8 ヘ
    {0xFF8D, kDakuten},     // U+30D9 ベ
    {0xFF8D, kHandakuten},  // U+30DA ペ
    {0xFF8E, 0},            // U+30DB ホ
    {0xFF8E, kDakuten},     // U+30DC ボ
    {0xFF8E, kHandakuten},  // U+30DD ポ
    {0xFF8F, 0},            // U+30DE マ
    {0xFF90, 0},            // U+30DF ミ
    {0xFF91, 0},            // U+30E0 ム
    {0xFF92, 0},            // U+30E1 メ
    {0xFF93, 0},            // U+30E2 モ
    {0xFF6C, 0},            // U+30E3 ャ
    {0xFF94, 0},            // U+30E4 ヤ
    {0xFF6D, 0},            // U+30E5 ュ
    {0xFF95, 0},            // U+30E6 ユ
    {0xFF6E, 0},            // U+30E7 ョ
    {0xFF96, 0},            // U+30E8 ヨ
    {0xFF97, 0},            // U+30E9 ラ
    {0xFF98, 0},            // U+30EA リ
    {0xFF99, 0},            // U+30EB ル
    {0xFF9A, 0},            // U+30EC レ
    {0xFF9B, 0},            // U+30ED ロ
    {0, 0},                 // U+30EE ヮ (archaic, no half-width)
    {0xFF9C, 0},            // U+30EF ワ
    {0, 0},                 // U+30F0 ヰ (archaic)
    {0, 0},                 // U+30F1 ヱ (archaic)
    {0xFF66, 0},            // U+30F2 ヲ
    {0xFF9D, 0},            // U+30F3 ン
    {0, 0},                 // U+30F4 ヴ (Mac Excel passes through unchanged)
    {0, 0},                 // U+30F5 ヵ (archaic)
    {0, 0},                 // U+30F6 ヶ (archaic)
    {0, 0},                 // U+30F7 ヷ (archaic)
    {0, 0},                 // U+30F8 ヸ (archaic)
    {0, 0},                 // U+30F9 ヹ (archaic)
    {0, 0},                 // U+30FA ヺ (archaic)
    {0xFF65, 0},            // U+30FB ・
    {0xFF70, 0},            // U+30FC ー
}};

// Appends the UTF-8 encoding of `cp` to `out`; a zero codepoint or an
// invalid codepoint yields no bytes.
void append_codepoint(std::string& out, std::uint32_t cp) {
  if (cp == 0) {
    return;
  }
  append_utf8_scalar(out, cp);
}

// The CP932 half-width form of a full-width punctuation or voicing mark, or 0.
char32_t halfwidth_mark(std::uint32_t cp) noexcept {
  switch (cp) {
    case 0x3002:  // 。
      return 0xFF61;
    case 0x300C:  // 「
      return 0xFF62;
    case 0x300D:  // 」
      return 0xFF63;
    case 0x3001:  // 、
      return 0xFF64;
    case 0x309B:  // ゛
      return 0xFF9E;
    case 0x309C:  // ゜
      return 0xFF9F;
    default:
      return 0;
  }
}

// ASC(text) - full-width to half-width conversion.
std::string asc_text(std::string_view src) {
  const LocaleFacts& facts = locale_facts(current_eval_profile());
  if (facts.dbcs_codepage == DbcsCodepage::kNone) {
    return std::string(src);
  }
  // Kana and yen conversion follow the single-byte katakana of CP932 (ja);
  // zh / ko leave them as-is (width.asc_voiced_ga, width.dbcs_unvoiced_row).
  const bool kana = facts.halfwidth_kana_single_byte;
  std::string out;
  out.reserve(src.size());
  std::string_view view = src;
  while (!view.empty()) {
    const Utf8DecodeResult d = decode_first_utf8_codepoint(view);
    if (!d.valid) {
      // Malformed leading byte: emit one byte verbatim and advance.
      out.push_back(view.front());
      view.remove_prefix(1);
      continue;
    }
    const std::uint32_t cp = d.codepoint;
    if (const char ascii = fullwidth_ascii_to_ascii(cp); ascii != '\0') {
      out.push_back(ascii);
    } else if (cp == 0x3000) {
      out.push_back(' ');
    } else if (kana && cp == 0xFFE5) {
      // Full-width yen sign -> ASCII backslash. Mac Excel ja-JP follows the
      // CP932 mapping where 0x5C is the yen position; the full-width yen
      // collapses to U+005C even though a half-width yen U+00A5 also exists.
      out.push_back('\\');
    } else if (const char32_t mark = kana ? halfwidth_mark(cp) : U'\0'; mark != U'\0') {
      append_codepoint(out, mark);
    } else if (kana && cp >= 0x30A1 && cp <= 0x30FC) {
      const auto& m = kKatakanaFullToHalf[cp - 0x30A1];
      if (m.first == 0) {
        // Archaic katakana without a half-width mapping: pass through.
        out.append(view.data(), d.byte_len);
      } else {
        append_codepoint(out, m.first);
        if (m.second != 0) {
          append_codepoint(out, m.second);
        }
      }
    } else {
      out.append(view.data(), d.byte_len);
    }
    view.remove_prefix(d.byte_len);
  }
  return out;
}

Value Asc(const Value* args, std::uint32_t /*arity*/, Arena& arena) {
  return text_detail::mapped_text(args, arena, &asc_text);
}

// JIS(text) / DBCS(text) - half-width to full-width conversion. Shared
// implementation; the two names differ only in registration.
std::string jis_text(std::string_view src) {
  const LocaleFacts& facts = locale_facts(current_eval_profile());
  if (facts.dbcs_codepage == DbcsCodepage::kNone) {
    return std::string(src);
  }
  // Half-width katakana stays as-is outside ja (width.dbcs_unvoiced_row).
  const bool kana = facts.halfwidth_kana_single_byte;
  std::string out;
  // Full-width codepoints are 3 UTF-8 bytes; a single ASCII input grows
  // to 3 bytes. Reserve generously to avoid re-allocations.
  out.reserve(src.size() * 3);
  std::string_view view = src;
  while (!view.empty()) {
    const Utf8DecodeResult d = decode_first_utf8_codepoint(view);
    if (!d.valid) {
      out.push_back(view.front());
      view.remove_prefix(1);
      continue;
    }
    const std::uint32_t cp = d.codepoint;
    if (cp == 0x20) {
      append_codepoint(out, 0x3000);
      view.remove_prefix(d.byte_len);
      continue;
    }
    if (cp >= 0x21 && cp <= 0x7E) {
      append_codepoint(out, cp + 0xFEE0);
      view.remove_prefix(d.byte_len);
      continue;
    }
    if (!kana && cp >= 0xFF61 && cp <= 0xFF9F) {
      out.append(view.data(), d.byte_len);
      view.remove_prefix(d.byte_len);
      continue;
    }
    if (is_halfwidth_katakana(cp)) {
      const std::uint16_t full_base = static_cast<std::uint16_t>(half_to_full_katakana_base(cp));
      view.remove_prefix(d.byte_len);
      // Peek the next codepoint for dakuten / handakuten merging.
      std::uint32_t emitted = full_base;
      if (!view.empty()) {
        const Utf8DecodeResult next = decode_first_utf8_codepoint(view);
        if (next.valid && next.codepoint == 0xFF9E) {
          const std::uint32_t voiced = voiced_full_from_base(full_base);
          if (voiced != 0) {
            emitted = voiced;
            view.remove_prefix(next.byte_len);
          }
        } else if (next.valid && next.codepoint == 0xFF9F) {
          const std::uint32_t semi = semi_voiced_full_from_base(full_base);
          if (semi != 0) {
            emitted = semi;
            view.remove_prefix(next.byte_len);
          }
        }
      }
      append_codepoint(out, emitted);
      continue;
    }
    if (cp >= 0xFF61 && cp <= 0xFF65) {
      // Half-width punctuation -> full-width CJK punctuation.
      append_codepoint(out, half_to_full_punctuation(cp));
      view.remove_prefix(d.byte_len);
      continue;
    }
    if (cp == 0xFF9E) {
      // Lone dakuten -> spacing voiced sound mark.
      append_codepoint(out, 0x309B);
      view.remove_prefix(d.byte_len);
      continue;
    }
    if (cp == 0xFF9F) {
      // Lone handakuten -> spacing semi-voiced sound mark.
      append_codepoint(out, 0x309C);
      view.remove_prefix(d.byte_len);
      continue;
    }
    // Everything else passes through unchanged.
    out.append(view.data(), d.byte_len);
    view.remove_prefix(d.byte_len);
  }
  return out;
}

Value Jis(const Value* args, std::uint32_t /*arity*/, Arena& arena) {
  return text_detail::mapped_text(args, arena, &jis_text);
}

}  // namespace

void register_text_width_builtins(FunctionRegistry& registry) {
  // `JIS` is the ja-JP spelling of DBCS; in invariant text Mac Excel does not know it (#NAME?).
  static constexpr builtins_detail::BuiltinRegistration functions[] = {
      {"ASC", 1u, 1u, &Asc},
      builtins_detail::absent_on_mac({"JIS", 1u, 1u, &Jis}),
      {"DBCS", 1u, 1u, &Jis},
  };
  builtins_detail::register_builtin_functions(registry, functions, sizeof(functions) / sizeof(functions[0]));
}

}  // namespace eval
}  // namespace formulon
