// The XSD `unsignedInt` / `nonNegativeInteger` lexicon of the XML parts: OOXML's index-shaped attributes
// (`<c s="N">`, `<f si="N">`, `<row r="N">`, pivot line items) read through this one lexer, so every
// layer that reads one decodes the same bytes the same way.

#ifndef FORMULON_UTILS_XSD_INT_H_
#define FORMULON_UTILS_XSD_INT_H_

#include <cstdint>
#include <string_view>

namespace formulon {

/// Parses `text` as a non-negative decimal integer.
///
/// The accepted lexical space is exactly a non-empty run of ASCII digits:
/// no sign, no surrounding whitespace, no trailing characters, and no
/// value past `UINT32_MAX`. Excel emits none of the tolerated-by-strtoul
/// variants for these attributes, so reading strictly loses nothing real
/// and keeps a malformed attribute from silently becoming a plausible
/// index.
///
/// Returns false and leaves `*out` unchanged on anything outside that
/// space. Each caller decides the disposition of a rejected value — the
/// schema default for a cosmetic attribute, a hard error for an index
/// that binds one cell to another — but both read paths must make the
/// same decision for the same attribute.
inline bool parse_xsd_nonneg_int(std::string_view text, std::uint32_t* out) noexcept {
  if (text.empty()) {
    return false;
  }
  std::uint64_t acc = 0;
  for (const char c : text) {
    if (c < '0' || c > '9') {
      return false;
    }
    acc = (acc * 10U) + static_cast<std::uint64_t>(c - '0');
    if (acc > 0xFFFFFFFFULL) {
      return false;
    }
  }
  *out = static_cast<std::uint32_t>(acc);
  return true;
}

}  // namespace formulon

#endif  // FORMULON_UTILS_XSD_INT_H_
