//
// Inline definitions of the tokenizer's per-codepoint cursor, shared by the
// dispatch loop in `tokenizer.cpp` and the scanners in `tokenizer_scan.cpp`
// so neither TU pays a call per codepoint. Internal to those two TUs.

#ifndef FORMULON_PARSER_TOKENIZER_CURSOR_H_
#define FORMULON_PARSER_TOKENIZER_CURSOR_H_

#include <cstddef>
#include <cstdint>

#include "parser/tokenizer.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace parser {

inline Tokenizer::CodepointInfo Tokenizer::peek_codepoint(std::size_t i) const noexcept {
  CodepointInfo info;
  if (i >= source_.size()) {
    return info;
  }
  const auto lead = static_cast<unsigned char>(source_[i]);
  if (lead < 0x80U) {
    info.codepoint = lead;
    info.byte_len = 1;
    info.utf16_units = 1;
    info.valid = true;
    return info;
  }
  const Utf8DecodeResult decoded = decode_first_utf8_codepoint(source_.substr(i));
  if (!decoded.valid) {
    info.byte_len = 1;  // skip one malformed byte
    info.utf16_units = 1;
    return info;
  }
  info.codepoint = decoded.codepoint;
  info.byte_len = static_cast<std::uint32_t>(decoded.byte_len);
  info.utf16_units = utf16_width(decoded.codepoint);
  info.valid = true;
  return info;
}

inline void Tokenizer::advance_one() {
  if (byte_pos_ >= source_.size()) {
    return;
  }
  const CodepointInfo info = peek_codepoint(byte_pos_);
  const char ch = source_[byte_pos_];
  if (ch == '\n') {
    ++line_;
    column_ = 1;
  } else if (ch == '\r') {
    ++line_;
    column_ = 1;
    // Swallow a paired LF if present so "\r\n" counts as one line break.
    if (byte_pos_ + 1 < source_.size() && source_[byte_pos_ + 1] == '\n') {
      // consume the CR here, the LF will advance on the next iteration but
      // will see column_ == 1 already; suppress the second line bump.
      byte_pos_ += 1;
      utf16_pos_ += info.utf16_units;
      // Advance across the LF without bumping line.
      const CodepointInfo lf = peek_codepoint(byte_pos_);
      byte_pos_ += lf.byte_len;
      utf16_pos_ += lf.utf16_units;
      return;
    }
  } else {
    column_ += info.utf16_units;
  }
  byte_pos_ += info.byte_len;
  utf16_pos_ += info.utf16_units;
}

inline void Tokenizer::advance_to(std::size_t end) {
  while (byte_pos_ < end) {
    advance_one();
  }
}

inline void Tokenizer::mark_start() noexcept {
  start_utf16_ = utf16_pos_;
  start_line_ = line_;
  start_column_ = column_;
}

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_TOKENIZER_CURSOR_H_
