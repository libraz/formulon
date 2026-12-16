//
// Implementation of the Excel formula tokenizer. See the header for
// the high-level contract. Key implementation choices:
//
//   * UTF-8 decoding is hand-rolled (no `<codecvt>` / ICU): we only need
//     byte-length and UTF-16 code-unit count per codepoint.
//   * Numbers keep 15 significant digits and are scaled the way Excel does
//     (`parse_excel_decimal` in `utils/double_parse.h`).
//   * String / quoted-sheet-name escapes expand into the tokenizer's arena
//     so token views remain stable for the lifetime of the tokenizer.
//   * The spilled-range `#` operator is disambiguated from `#error!` by
//     lookahead: `#` immediately after a CellRef with no whitespace gap
//     becomes `Hash`; otherwise we try to match an error-literal catalog.
//
// The file intentionally keeps each scanner small and self-contained so
// future harderning (e.g. dot-notation ranges, structured-ref keywords) can
// slot in without touching the main dispatch loop.

#include "parser/tokenizer.h"

#include <cstdint>
#include <cstring>
#include <iterator>
#include <string_view>

#include "excel_locale.h"
#include "parser/parser_detail.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace parser {

namespace {

// UTF-8 BOM and UTF-16 LE BOM (as 2 bytes) for the source-prefix check.
constexpr std::string_view kUtf16LeBom = "\xFF\xFE";

// Byte length of a `[Book]Name` written with no `!` at the `[` at `pos`, a
// name Excel stores verbatim; 0 when the text there is not that shape. A
// decimal book, and a name followed by `!`, `(` or `:`, are excluded.
std::size_t BracketNameLength(std::string_view source, std::size_t pos) noexcept {
  const std::size_t book_len = detail::BareQualifierRunLength(source, pos + 1);
  std::size_t end = pos + 1 + book_len;
  if (book_len == 0 || end >= source.size() || source[end] != ']') {
    return 0;
  }
  const bool decimal = detail::IsAllAsciiDigits(source.substr(pos + 1, end - pos - 1));
  const std::size_t name_len = detail::BareQualifierRunLength(source, end + 1);
  end += 1 + name_len;
  if (decimal || name_len == 0) {
    return 0;
  }
  if (end < source.size() && (source[end] == '!' || source[end] == '(' || source[end] == ':')) {
    return 0;
  }
  return end - pos;
}

}  // namespace

// ---------------------------------------------------------------------------
// Static helpers
// ---------------------------------------------------------------------------

bool Tokenizer::is_ident_start_byte(unsigned char c) noexcept {
  // Only UTF-8 leading bytes (>= 0xC0) are valid identifier starts.
  // U+0080..U+00BF are continuation bytes; treating them as start bytes
  // lets a stray continuation slip into the identifier slot and pulls
  // subsequent token boundaries off by one byte.
  // `\` is Excel's third legal name-manager start character (alongside a
  // letter and `_`) for a defined name -- `scan_ident_or_cellref_or_bool`
  // consumes it explicitly before the continuation loop, since it is not
  // itself a `formula_prefix_is_ident_byte`.
  return strings::is_ascii_alpha(static_cast<char>(c)) || c == '_' || c == '\\' || c >= 0xC0;
}

namespace {

struct SingleCharToken {
  char ch;
  TokenKind kind;
};

// Characters that always lex as one token with no side effect.
constexpr SingleCharToken kSingleCharTokens[] = {
    {',', TokenKind::Comma},   {';', TokenKind::Semicolon}, {'!', TokenKind::Bang},  {'+', TokenKind::Plus},
    {'-', TokenKind::Minus},   {'*', TokenKind::Star},      {'/', TokenKind::Slash}, {'^', TokenKind::Caret},
    {'%', TokenKind::Percent}, {'&', TokenKind::Ampersand}, {'=', TokenKind::Eq},    {'@', TokenKind::At},
};

bool single_char_kind(char c, TokenKind* out) noexcept {
  for (const SingleCharToken& entry : kSingleCharTokens) {
    if (entry.ch == c) {
      *out = entry.kind;
      return true;
    }
  }
  return false;
}

}  // namespace

bool Tokenizer::is_bool_word(std::string_view word, bool* out) noexcept {
  if (strings::case_insensitive_eq(word, "TRUE")) {
    *out = true;
    return true;
  }
  if (strings::case_insensitive_eq(word, "FALSE")) {
    *out = false;
    return true;
  }
  return false;
}

bool Tokenizer::is_bool_name(std::string_view word, bool* out) const noexcept {
  if (is_bool_word(word, out)) {
    return true;
  }
  if (opts_.locale == nullptr) {
    return false;
  }
  const LocaleFacts& f = *opts_.locale;
  if (strings::case_insensitive_eq(word, f.true_name)) {
    *out = true;
    return true;
  }
  if (strings::case_insensitive_eq(word, f.false_name)) {
    *out = false;
    return true;
  }
  return false;
}

bool Tokenizer::match_locale_error(std::string_view run, ErrorCode* out, std::size_t* match_len) const noexcept {
  if (opts_.locale == nullptr) {
    return false;
  }
  for (std::size_t i = 0; i < opts_.locale->error_names.size(); ++i) {
    const std::string_view name = opts_.locale->error_names[i];
    if (name != kErrorTable[i].display_name && strings::case_insensitive_starts_with(run, name)) {
      *out = static_cast<ErrorCode>(i);
      *match_len = name.size();
      return true;
    }
  }
  return false;
}

bool Tokenizer::scan_locale_char(unsigned char c) {
  const LocaleFacts& f = *opts_.locale;
  const char ch = static_cast<char>(c);
  if (brace_depth_ > 0) {
    if (ch == f.array_column_separator) {
      emit_single_char(TokenKind::Comma);
      return true;
    }
    if (ch == f.array_row_separator) {
      emit_single_char(TokenKind::Semicolon);
      return true;
    }
  } else if (ch == f.list_separator) {
    emit_single_char(TokenKind::Comma);
    return true;
  }
  if (ch == decimal_ && ch != '.' && byte_pos_ + 1 < source_.size() &&
      strings::is_ascii_digit(source_[byte_pos_ + 1])) {
    scan_number();
    return true;
  }
  return false;
}

bool Tokenizer::match_error_literal(std::string_view run, ErrorCode* out, std::size_t* match_len) noexcept {
  // Longest prefix wins so an error literal followed by an operator or
  // reference (`#REF!/2`, `#N/A/B1`, `#DIV/0!/A1`) commits on the literal alone.
  std::size_t best_len = 0;
  for (std::size_t i = 0; i < std::size(kErrorTable); ++i) {
    const std::string_view text = kErrorTable[i].display_name;
    if (text.size() > best_len && strings::case_insensitive_starts_with(run, text)) {
      *out = static_cast<ErrorCode>(i);
      best_len = text.size();
    }
  }
  if (best_len == 0) {
    return false;
  }
  *match_len = best_len;
  return true;
}

bool Tokenizer::looks_like_cellref(std::string_view run, bool* letters_only) noexcept {
  *letters_only = false;
  std::string_view letters;
  std::string_view digits;
  bool col_abs = false;
  bool row_abs = false;
  if (!detail::SplitA1Run(run, &letters, &digits, &col_abs, &row_abs)) {
    return false;
  }
  // Check column limit.
  if (detail::DecodeColumnLetters(letters) == 0) {
    return false;
  }
  if (digits.empty()) {
    // Letter-only with an optional leading `$`: treated as identifier-like.
    // The caller re-emits as Ident.
    if (col_abs || row_abs) {
      // `$A` or `A$` without digits is still malformed.
      return false;
    }
    *letters_only = true;
    return false;
  }
  if (digits.size() > detail::kMaxRowDigits) {
    return false;
  }
  const std::uint64_t row = detail::DecodeDigitRunClamped(digits, a1::kMaxRows);
  return row != 0 && row <= a1::kMaxRows;
}

// ---------------------------------------------------------------------------
// Construction and public API
// ---------------------------------------------------------------------------

Tokenizer::Tokenizer(std::string_view source, TokenizerOptions opts) noexcept
    : source_(source),
      opts_(opts),
      arena_(4096),
      decimal_(opts.locale != nullptr ? opts.locale->decimal_separator : '.') {}

const std::vector<Token>& Tokenizer::tokens() {
  if (done_) {
    return tokens_;
  }
  done_ = true;

  // BOM handling: strip a leading UTF-8 or UTF-16-LE BOM silently.
  if (source_.size() >= detail::kUtf8Bom.size() &&
      std::memcmp(source_.data(), detail::kUtf8Bom.data(), detail::kUtf8Bom.size()) == 0) {
    byte_pos_ = detail::kUtf8Bom.size();
  } else if (source_.size() >= kUtf16LeBom.size() &&
             std::memcmp(source_.data(), kUtf16LeBom.data(), kUtf16LeBom.size()) == 0) {
    byte_pos_ = kUtf16LeBom.size();
  }
  // Note: BOM bytes are *not* counted in UTF-16 offsets, so utf16_pos_ stays
  // at 0 here. This matches Excel's "BOM is invisible" contract.

  // Bound the scan to the length cap before any scanner runs. The loop
  // below only re-checks the cap between tokens, so an input that is one
  // enormous token (a string literal, an identifier, a quoted sheet name)
  // would otherwise be consumed whole no matter how long it is. Trimming
  // the view keeps every scanner inside the budget; `source_` still points
  // into the caller's buffer, so token lexemes stay valid.
  const std::size_t capped_end = length_capped_end(byte_pos_);
  const bool over_length = capped_end < source_.size();
  if (over_length) {
    source_ = source_.substr(0, capped_end);
  }

  while (byte_pos_ < source_.size()) {
    const unsigned char c = static_cast<unsigned char>(source_[byte_pos_]);

    // Mid-input BOM: consume the 3 bytes (or 2 for UTF-16 LE) and record an
    // error. We handle UTF-8 BOM here because the sentinel is unambiguous.
    if (c == 0xEFU && source_.substr(byte_pos_, detail::kUtf8Bom.size()) == detail::kUtf8Bom) {
      reject_codepoint(LexerErrorCode::InvalidCharacter);
      continue;
    }

    // Whitespace.
    if (detail::IsFormulaWhitespace(static_cast<char>(c))) {
      scan_whitespace();
      continue;
    }

    // Non-whitespace "space-like" bytes that Excel doesn't accept. Fullwidth
    // space U+3000 (0xE3 0x80 0x80) falls into this bucket because we must
    // not confuse it with the intersection operator.
    if (c == 0xE3U && source_.substr(byte_pos_, detail::kIdeographicSpace.size()) == detail::kIdeographicSpace) {
      reject_codepoint(LexerErrorCode::InvalidCharacter);
      continue;
    }

    if (opts_.locale != nullptr && bracket_depth_ == 0 && scan_locale_char(c)) {
      continue;
    }

    if (TokenKind single_kind; single_char_kind(static_cast<char>(c), &single_kind)) {
      emit_single_char(single_kind);
      continue;
    }

    // Dispatch on the leading byte.
    switch (c) {
      case '"':
        // Inside a bracket a double quote is a column-name character.
        if (bracket_depth_ > 0) {
          emit_single_char(TokenKind::Ident);
        } else {
          scan_quoted('"', TokenKind::String, LexerErrorCode::UnterminatedString);
        }
        continue;
      case '\'':
        // Inside a bracket an apostrophe is the ECMA-376 18.5.1.10
        // structured-reference escape prefix, never a sheet-name quote.
        if (bracket_depth_ > 0) {
          scan_structured_ref_escape();
        } else {
          scan_quoted('\'', TokenKind::SheetName, LexerErrorCode::UnterminatedSheetQuote);
        }
        continue;
      case '#':
        scan_error_literal();
        continue;
      case '(':
        emit_single_char(TokenKind::LParen);
        continue;
      case ')':
        emit_single_char(TokenKind::RParen);
        // `OFFSET(A1,1,0)#` and `(A4)#` both anchor on what the closing
        // parenthesis ends.
        last_anchor_tail_end_byte_ = byte_pos_;
        continue;
      case '{':
        emit_single_char(TokenKind::LBrace);
        ++brace_depth_;
        continue;
      case '}':
        emit_single_char(TokenKind::RBrace);
        if (brace_depth_ > 0) {
          --brace_depth_;
        }
        continue;
      case '[':
        if (bracket_depth_ == 0 && at_operand_start()) {
          if (try_scan_external_qualifier()) {
            continue;
          }
          if (const std::size_t len = BracketNameLength(source_, byte_pos_); len != 0) {
            const std::size_t start = byte_pos_;
            mark_start();
            advance_to(start + len);
            emit(TokenKind::Ident, start);
            last_anchor_tail_end_byte_ = byte_pos_;
            continue;
          }
        }
        emit_single_char(TokenKind::LBracket);
        ++bracket_depth_;
        continue;
      case ']':
        emit_single_char(TokenKind::RBracket);
        if (bracket_depth_ > 0) {
          --bracket_depth_;
        }
        continue;
      case ':':
        scan_colon();
        continue;
      case '<':
        scan_lt();
        continue;
      case '>':
        scan_gt();
        continue;
      default:
        break;
    }

    // A sheet qualifier, whatever the run would otherwise tokenize as.
    if (bracket_depth_ == 0 &&
        (strings::is_ascii_digit(static_cast<char>(c)) || (c != '\\' && is_ident_start_byte(c))) &&
        try_scan_local_sheet_qualifier()) {
      continue;
    }

    // `.:` / `.:.` after a range endpoint the scanners stopped short of.
    if (c == '.' && byte_pos_ + 1 < source_.size() && source_[byte_pos_ + 1] == ':') {
      scan_colon();
      continue;
    }

    // Digits: number literal.
    if (strings::is_ascii_digit(static_cast<char>(c)) ||
        (c == static_cast<unsigned char>(decimal_) && byte_pos_ + 1 < source_.size() &&
         strings::is_ascii_digit(source_[byte_pos_ + 1]))) {
      scan_number();
      continue;
    }

    // `$` only makes sense as the leading anchor of a reference. Route `$`
    // followed by a letter into the ident/cellref scanner (`$A1`, `$A:$A`);
    // `$` followed by a digit is an absolute row anchor (`$1:$1`), scanned
    // here as a Number token whose lexeme retains the `$` so the parser's
    // whole-row path can carry the row_abs flag. Anything else is invalid.
    if (c == '$') {
      if (byte_pos_ + 1 < source_.size() && strings::is_ascii_alpha(static_cast<char>(source_[byte_pos_ + 1]))) {
        scan_ident_or_cellref_or_bool();
        continue;
      }
      if (byte_pos_ + 1 < source_.size() && strings::is_ascii_digit(source_[byte_pos_ + 1])) {
        const std::size_t num_start = byte_pos_;
        mark_start();
        advance_one();  // consume '$'
        double value = 0.0;
        while (byte_pos_ < source_.size() && strings::is_ascii_digit(source_[byte_pos_])) {
          value = value * 10.0 + static_cast<double>(source_[byte_pos_] - '0');
          advance_one();
        }
        Token& t = emit(TokenKind::Number, num_start);
        t.number = value;
        t.is_integer = true;
        continue;
      }
      const std::size_t err_start = byte_pos_;
      mark_start();
      advance_one();
      emit(TokenKind::Invalid, err_start);
      record_error(LexerErrorCode::InvalidReference, err_start);
      continue;
    }

    // Identifier / cell-ref / bool-literal start.
    if (is_ident_start_byte(c)) {
      scan_ident_or_cellref_or_bool();
      continue;
    }

    // Unclassifiable byte: emit an error and consume one codepoint.
    reject_codepoint(LexerErrorCode::InvalidCharacter);
  }

  // The scan was bounded above, so the loop ends at the cap without noticing;
  // report the truncation here.
  if (over_length) {
    mark_start();
    record_error(LexerErrorCode::ExcessiveLength, byte_pos_);
  }

  // Always terminate with Eof. The range is a zero-width slice at the
  // current UTF-16 offset.
  Token eof;
  eof.kind = TokenKind::Eof;
  eof.range.start = utf16_pos_;
  eof.range.end = utf16_pos_;
  eof.range.line = line_;
  eof.range.column = column_;
  eof.lexeme = std::string_view(source_.data() + byte_pos_, 0);
  tokens_.push_back(eof);
  return tokens_;
}

// ---------------------------------------------------------------------------
// Position bookkeeping and per-codepoint advance
// ---------------------------------------------------------------------------

Tokenizer::CodepointInfo Tokenizer::peek_codepoint(std::size_t i) const noexcept {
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
  info.utf16_units = decoded.codepoint > 0xFFFFu ? 2U : 1U;
  info.valid = true;
  return info;
}

std::size_t Tokenizer::length_capped_end(std::size_t start) const noexcept {
  // UTF-16 units never exceed the byte count, so a short enough tail cannot hit the cap.
  if (start <= source_.size() && source_.size() - start <= opts_.max_formula_length_utf16) {
    return source_.size();
  }
  std::uint32_t units = 0;
  std::size_t pos = start;
  while (pos < source_.size()) {
    if (units >= opts_.max_formula_length_utf16) {
      return pos;
    }
    const CodepointInfo info = peek_codepoint(pos);
    pos += info.byte_len;
    units += info.utf16_units;
  }
  return source_.size();
}

void Tokenizer::advance_one() {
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

void Tokenizer::advance_to(std::size_t end) {
  while (byte_pos_ < end) {
    advance_one();
  }
}

void Tokenizer::mark_start() noexcept {
  start_utf16_ = utf16_pos_;
  start_line_ = line_;
  start_column_ = column_;
}

TextRange Tokenizer::make_range() const noexcept {
  TextRange r;
  r.start = start_utf16_;
  r.end = utf16_pos_;
  r.line = start_line_;
  r.column = start_column_;
  return r;
}

Token& Tokenizer::emit(TokenKind kind, std::size_t lex_start) {
  Token t;
  t.kind = kind;
  t.range = make_range();
  t.lexeme = std::string_view(source_.data() + lex_start, byte_pos_ - lex_start);
  tokens_.push_back(t);
  return tokens_.back();
}

void Tokenizer::emit_single_char(TokenKind kind) {
  const std::size_t start = byte_pos_;
  mark_start();
  advance_one();
  emit(kind, start);
}

void Tokenizer::reject_codepoint(LexerErrorCode code) {
  // `advance_one()` keeps the UTF-16 offset in step; mark first so the range starts here.
  const std::size_t err_start = byte_pos_;
  mark_start();
  advance_one();
  record_error(code, err_start);
}

void Tokenizer::record_error(LexerErrorCode code, std::size_t err_start) {
  LexerError e;
  e.code = code;
  e.range = make_range();
  e.lexeme = std::string_view(source_.data() + err_start, byte_pos_ - err_start);
  errors_.push_back(e);
}

}  // namespace parser
}  // namespace formulon
