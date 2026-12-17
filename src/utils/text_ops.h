//
// Pure UTF-8 / UTF-16 helpers used by Formulon's text built-ins. Excel
// measures every text position and length in UTF-16 code units, while we
// store strings as UTF-8 byte sequences. The functions in this header are
// the bridge: they convert between UTF-16 unit offsets and UTF-8 byte
// offsets, slice substrings on UTF-16 boundaries, and apply ASCII case
// folding without pulling in a locale layer.
//
// This translation unit deliberately depends only on the standard library:
// no `Value`, no `Arena`, no parser headers. That keeps the helpers reusable
// from both the evaluator and any future text-rendering code, and keeps the
// dependency graph tight for the WASM size budget.

#ifndef FORMULON_UTILS_TEXT_OPS_H_
#define FORMULON_UTILS_TEXT_OPS_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

namespace formulon {

/// Returns the byte offset in `text` that begins at UTF-16 unit `units_offset`.
/// `units_offset` is clamped to `utf16_units_in(text)`. The returned byte offset
/// always aligns to a UTF-8 codepoint boundary (never lands inside a multi-byte
/// sequence).
///
/// If `units_offset` falls between the two halves of a surrogate pair (i.e. the
/// caller asked for an offset that splits a supplementary-plane codepoint), the
/// returned byte offset is positioned AFTER the full codepoint. This matches
/// Excel's behavior — Excel rounds up to the next codepoint boundary in the
/// rare case a slice would split a surrogate pair.
std::size_t utf16_to_byte_offset(std::string_view text, std::uint32_t units_offset) noexcept;

/// The rounding-down counterpart of `utf16_to_byte_offset`: when
/// `units_offset` falls between the two halves of a surrogate pair, the
/// returned byte offset is positioned BEFORE the full codepoint. Otherwise
/// the two agree.
///
/// This is the rounding a slice's *start* needs. Rounding a start up skips
/// the split codepoint entirely, and when the requested slice is the tail of
/// the text there is nothing left after it — `RIGHT("abc\U0001F642", 1)`
/// would be the empty string rather than the emoji. Rounding the start down
/// and the end up means a slice that would split a surrogate pair always
/// widens to whole codepoints instead of collapsing.
std::size_t utf16_to_byte_offset_floor(std::string_view text, std::uint32_t units_offset) noexcept;

/// Returns a substring of `text` covering UTF-16 units [start_units, start_units + length_units).
/// Both bounds are clamped to the text's UTF-16 length. Returns an owned `std::string`
/// because the result may differ in byte length from any view into `text`.
///
/// The start rounds down and the end rounds up, so LEFT / MID / RIGHT all
/// widen a surrogate-splitting slice to whole codepoints in the same
/// direction. A non-empty `text` with `length_units >= 1` and an in-range
/// start therefore never yields an empty result.
std::string utf16_substring(std::string_view text, std::uint32_t start_units, std::uint32_t length_units);

/// What a text position or length counts: UTF-16 code units, or whole code
/// points (a supplementary-plane character is one position, never two).
enum class TextIndexUnit : std::uint8_t { kUtf16Units, kCodePoints };

/// Number of `unit`s in `text`.
std::uint32_t text_index_length(std::string_view text, TextIndexUnit unit) noexcept;

/// `text` as LEN counts it and FIND / SEARCH look through it: under code
/// points a lone high surrogate in the last position is left out (Mac Excel).
std::string_view text_without_trailing_high_surrogate(std::string_view text, TextIndexUnit unit) noexcept;

/// Byte offset of position `index` (0-based) in `text`, clamped to its length.
std::size_t text_index_to_byte_offset(std::string_view text, std::uint32_t index, TextIndexUnit unit) noexcept;

/// The `length` positions of `text` starting at position `start`, both clamped.
std::string text_index_substring(std::string_view text, std::uint32_t start, std::uint32_t length, TextIndexUnit unit);

/// Encodes a Unicode scalar value as UTF-8 (1-4 bytes). A surrogate
/// (U+D800..U+DFFF) or a value above U+10FFFF is not a scalar and encodes to
/// an empty string.
std::string encode_utf8_scalar(std::uint32_t codepoint);

/// Appends `encode_utf8_scalar(codepoint)` to `out`.
void append_utf8_scalar(std::string& out, std::uint32_t codepoint);

/// Encodes any code point as UTF-8 for text that may carry a lone surrogate:
/// a surrogate is written as its 3-byte form, and a value above U+10FFFF as
/// U+FFFD.
std::string encode_utf8_codepoint(std::uint32_t codepoint);

/// Appends `encode_utf8_codepoint(codepoint)` to `out`.
void append_utf8_codepoint(std::string& out, std::uint32_t codepoint);

/// True when `text` carries a lone surrogate in its 3-byte form (ED A0..BF),
/// as text read from a file can.
bool contains_lone_surrogate(std::string_view text) noexcept;

/// Replaces each lone surrogate's 3-byte form in `text` with U+0020.
void replace_lone_surrogates_with_space(std::string& text);

/// Result of decoding the first UTF-8 codepoint in a byte sequence.
/// `valid` is false when `text` is empty or the leading bytes form a
/// malformed / truncated sequence.
struct Utf8DecodeResult {
  bool valid;
  std::uint32_t codepoint;
  std::size_t byte_len;
};

/// Decodes the first UTF-8 codepoint in `text`. On a malformed leading byte,
/// truncated continuation, or empty input, returns `{false, 0, 0}`. Used by
/// UNICODE() and the formula tokenizer.
Utf8DecodeResult decode_first_utf8_codepoint(std::string_view text) noexcept;

/// Lenient single-step UTF-8 decoder. Decodes the codepoint starting at
/// `text[i]` (caller must guarantee `i < text.size()`), writes the consumed
/// byte length into `*out_bytes`, and returns the codepoint.
///
/// Lenient handling on malformed input matches the engine's prevailing
/// `decode_utf8` / `next_utf8_step` convention used by JP folding,
/// criteria wildcards, and DBCS text helpers: every malformed-leading-byte,
/// truncated, or bad-continuation case returns U+FFFD with `*out_bytes = 1`
/// so the caller can simply advance by `*out_bytes` and resynchronise.
/// When `i >= text.size()` the function returns U+FFFD with
/// `*out_bytes = 0` (matches the pre-existing `criteria.cpp` guard).
///
/// Distinct from `decode_first_utf8_codepoint`, which signals "invalid"
/// via a `valid=false` flag instead of advancing by one byte.
std::uint32_t decode_utf8_step(std::string_view text, std::size_t i, std::size_t* out_bytes) noexcept;

}  // namespace formulon

#endif  // FORMULON_UTILS_TEXT_OPS_H_
