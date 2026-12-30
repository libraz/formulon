//
// Per-kind scanners of the Excel formula tokenizer: whitespace, quoted
// strings and sheet names, numbers, error literals, identifiers / cell
// references / booleans, sheet and external-book qualifiers, and the
// comparison and colon operators. The dispatch loop and static classifiers
// live in `tokenizer.cpp`, the per-codepoint cursor in `tokenizer_cursor.h`.
//

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "excel_locale.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/parser_detail.h"
#include "parser/structured_ref_payload.h"
#include "parser/tokenizer.h"
#include "parser/tokenizer_cursor.h"
#include "utils/double_parse.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {

namespace {

constexpr std::uint32_t kBomCodepoint = 0xFEFF;
constexpr std::uint32_t kIdeographicSpaceCodepoint = 0x3000;

}  // namespace

// ---------------------------------------------------------------------------
// Per-kind scanners
// ---------------------------------------------------------------------------

void Tokenizer::scan_whitespace() {
  const std::size_t start = byte_pos_;
  mark_start();
  while (byte_pos_ < source_.size() && detail::IsFormulaWhitespace(source_[byte_pos_])) {
    advance_one();
  }
  emit(TokenKind::Whitespace, start);
}

void Tokenizer::scan_quoted(char quote, TokenKind kind, LexerErrorCode unterminated) {
  const std::size_t start = byte_pos_;
  mark_start();
  advance_one();  // consume the opening quote.

  // `buf` is built only once a doubled quote makes the payload differ from the source slice.
  const std::size_t body_begin = byte_pos_;
  std::size_t body_end = body_begin;
  std::string buf;
  bool escaped = false;
  bool terminated = false;
  while (byte_pos_ < source_.size()) {
    const char ch = source_[byte_pos_];
    if (ch == quote) {
      // Doubled quote escape.
      if (byte_pos_ + 1 < source_.size() && source_[byte_pos_ + 1] == quote) {
        if (!escaped) {
          escaped = true;
          buf.assign(source_.substr(body_begin, byte_pos_ - body_begin));
        }
        buf.push_back(quote);
        advance_one();
        advance_one();
        continue;
      }
      // Closing quote.
      body_end = byte_pos_;
      advance_one();
      terminated = true;
      break;
    }
    // `advance_one` takes a CRLF pair as one step; append every byte it consumed.
    const std::size_t from = byte_pos_;
    advance_one();
    if (escaped) {
      buf.append(source_.data() + from, byte_pos_ - from);
    }
  }
  if (!terminated) {
    body_end = byte_pos_;
  }

  Token& t = emit(kind, start);
  // Intern the resolved payload into the arena so the view outlives `buf`.
  t.text = arena_.intern(escaped ? std::string_view(buf) : source_.substr(body_begin, body_end - body_begin));

  if (!terminated) {
    record_error(unterminated, start);
  }
}

void Tokenizer::scan_structured_ref_escape() {
  const std::size_t start = byte_pos_;
  mark_start();
  advance_one();  // consume the escape apostrophe.
  if (byte_pos_ < source_.size()) {
    advance_one();  // the escaped codepoint is literal, whatever it is.
  }
  emit(TokenKind::Ident, start);
}

void Tokenizer::scan_number() {
  const std::size_t start = byte_pos_;
  mark_start();

  bool saw_dot = false;
  bool saw_exp = false;
  bool is_integer = true;

  // Integer / fractional parts.
  while (byte_pos_ < source_.size()) {
    const char ch = source_[byte_pos_];
    if (strings::is_ascii_digit(ch)) {
      advance_one();
      continue;
    }
    if (ch == decimal_ && !saw_dot && !saw_exp) {
      // `1.:3` is a leading-trim row range, not the literal `1.`.
      if (decimal_ == '.' && byte_pos_ + 1 < source_.size() && source_[byte_pos_ + 1] == ':' && byte_pos_ > start) {
        break;
      }
      saw_dot = true;
      is_integer = false;
      advance_one();
      continue;
    }
    if ((ch == 'e' || ch == 'E') && !saw_exp) {
      saw_exp = true;
      is_integer = false;
      advance_one();
      if (byte_pos_ < source_.size() && (source_[byte_pos_] == '+' || source_[byte_pos_] == '-')) {
        advance_one();
      }
      // Require at least one exponent digit.
      bool have_exp_digit = false;
      while (byte_pos_ < source_.size() && strings::is_ascii_digit(source_[byte_pos_])) {
        have_exp_digit = true;
        advance_one();
      }
      if (!have_exp_digit) {
        emit(TokenKind::Invalid, start);
        record_error(LexerErrorCode::InvalidNumberLiteral, start);
        return;
      }
      break;
    }
    break;
  }

  std::string_view lex(source_.data() + start, byte_pos_ - start);

  // Reject an immediately-following second '.' as in `1.2.3`. Without this
  // check the main loop would produce Number("1.2"), Invalid or similar;
  // flagging it here yields the more actionable diagnostic.
  if (byte_pos_ < source_.size() && source_[byte_pos_] == decimal_ &&
      !(decimal_ == '.' && byte_pos_ + 1 < source_.size() && source_[byte_pos_ + 1] == ':')) {
    // Absorb the offending run up to the next whitespace / operator so the
    // diagnostic lexeme covers the whole malformed literal.
    while (byte_pos_ < source_.size() &&
           (strings::is_ascii_digit(source_[byte_pos_]) || source_[byte_pos_] == decimal_)) {
      advance_one();
    }
    emit(TokenKind::Invalid, start);
    record_error(LexerErrorCode::InvalidNumberLiteral, start);
    return;
  }

  // Apply Excel's 15-significant-digit rule before parsing. The original
  // lexeme is still recorded on the token for diagnostics.
  std::string invariant;
  std::string_view numeric_lex = lex;
  if (decimal_ != '.') {
    invariant.assign(lex);
    for (char& ch : invariant) {
      if (ch == decimal_) {
        ch = '.';
      }
    }
    numeric_lex = invariant;
  }
  double value = 0.0;
  // A nonzero literal whose leading digit lies below Excel's range, or whose
  // value overflows, is a syntax error. A finite literal above the range
  // reads: stored text spells every finite number a formula holds, and entry
  // refuses those itself.
  if (!parse_excel_literal(numeric_lex, &value) &&
      !(parse_excel_decimal(numeric_lex, &value) && std::isfinite(value) && std::fabs(value) >= 1.0)) {
    emit(TokenKind::Invalid, start);
    record_error(LexerErrorCode::InvalidNumberLiteral, start);
    return;
  }

  Token& t = emit(TokenKind::Number, start);
  t.number = value;
  t.is_integer = is_integer;
}

void Tokenizer::scan_error_literal() {
  const std::size_t start = byte_pos_;
  mark_start();

  // Spilled-range `#`: emitted if the previous token can end a spill
  // anchor and there was no whitespace between. Whitespace before the `#`
  // becomes Whitespace then Hash (the parser decides). The parser is what
  // rules on whether the anchor shape is legal; the tokenizer only has to
  // stop reading `#` as the opening byte of an error literal.
  if (last_anchor_tail_end_byte_ == byte_pos_) {
    advance_one();
    emit(TokenKind::Hash, start);
    last_anchor_tail_end_byte_ = static_cast<std::size_t>(-1);
    return;
  }

  // Otherwise try to match an error literal. Scan a reasonable run first so
  // we can compare it against the catalog verbatim.
  std::size_t probe = byte_pos_ + 1;  // skip '#'
  while (probe < source_.size()) {
    const unsigned char c = static_cast<unsigned char>(source_[probe]);
    // Accept letters, digits, `/`, `_`, `?`, `!`, `.` and non-ASCII bytes:
    // enough to cover every error-literal spelling, localized ones
    // (`#Н/Д`, `#DELING.DOOR.0!`) included. Stop before whitespace / operators.
    if (strings::is_ascii_alpha(static_cast<char>(c)) || strings::is_ascii_digit(static_cast<char>(c)) || c == '/' ||
        c == '_' || c == '?' || c == '!' || c == '.' || c >= 0x80) {
      ++probe;
      continue;
    }
    break;
  }
  std::string_view run(source_.data() + byte_pos_, probe - byte_pos_);
  ErrorCode code;
  std::size_t match_len = 0;
  if (match_error_literal(run, &code, &match_len) || match_locale_error(run, &code, &match_len)) {
    // Consume only the matched literal. Any trailing run bytes (an operator
    // or reference glued to the literal) stay for the main loop.
    const std::size_t match_end = byte_pos_ + match_len;
    advance_to(match_end);
    emit(TokenKind::ErrorLiteral, start).error_code = code;
    return;
  }

  // `#REF!#`: a `#` glued to a Ref error literal that opens no known error
  // literal is the spill operator on a collapsed anchor.
  if (!tokens_.empty()) {
    const Token& prev = tokens_.back();
    if (prev.kind == TokenKind::ErrorLiteral && prev.error_code == ErrorCode::Ref &&
        prev.lexeme.data() + prev.lexeme.size() == source_.data() + byte_pos_) {
      advance_one();
      emit(TokenKind::Hash, start);
      return;
    }
  }

  // Fallback: consume the run as Invalid so the parser can proceed past it.
  advance_to(probe);
  emit(TokenKind::Invalid, start);
  // A specifier inside a table reference's brackets is payload, read by the parser; it is no error to count.
  if (bracket_depth_ == 0U || !is_specifier_first_word(run)) {
    record_error(LexerErrorCode::InvalidErrorLiteral, start);
  }
}

void Tokenizer::scan_ident_or_cellref_or_bool() {
  const std::size_t start = byte_pos_;
  mark_start();

  // Optional leading `\` (defined-name start character; see
  // `is_ident_start_byte`). It is not a `formula_prefix_is_ident_byte`, so it has to
  // be consumed here rather than falling into the loop below; a CellRef
  // never carries one, so `looks_like_cellref` rejects the run unchanged.
  if (byte_pos_ < source_.size() && source_[byte_pos_] == '\\') {
    advance_one();
  }

  // True when the `.` before the `:` at the cursor belongs to `head` as a name (`A1.`) instead of the operator.
  const auto joins_unformed_leading_dot = [this](std::string_view head) {
    const std::size_t colon = byte_pos_ + 1;
    // `.:.` is a trailing or both-sided operator, and a `$` keeps the endpoint from taking the dot.
    if ((colon + 1 < source_.size() && source_[colon + 1] == '.') || head.find('$') != std::string_view::npos) {
      return false;
    }
    // A quoted or bracketed span qualifier keeps the endpoint's tokens; a bare `S1:S2!` is a range operator, so the dot
    // joins.
    std::size_t n = tokens_.size();
    if (n >= 2 && tokens_[n - 1].kind == TokenKind::Bang) {
      const Token& qualifier = tokens_[n - 2];
      if ((qualifier.kind == TokenKind::SheetName || qualifier.kind == TokenKind::ExternalQualifier) &&
          qualifier.lexeme.find(':') != std::string_view::npos) {
        return false;
      }
      if (n >= 4 && (qualifier.kind == TokenKind::Ident || qualifier.kind == TokenKind::Bool) &&
          tokens_[n - 3].kind == TokenKind::Colon && tokens_[n - 3].trim == TrimRefMode::None &&
          (tokens_[n - 4].kind == TokenKind::Ident || tokens_[n - 4].kind == TokenKind::SheetName)) {
        // Joining under `S1:TRUE!` too leaves the parser to refuse the span, as Excel does
        // (`SUM(Sheet1:TRUE!A1.:A10)`).
        return true;
      }
    }
    // The head closes an area when a plain `:` that follows an endpoint sits just before it.
    while (n > 0 && tokens_[n - 1].kind == TokenKind::Whitespace) {
      --n;
    }
    bool closes_area = false;
    if (n >= 2 && tokens_[n - 1].kind == TokenKind::Colon && tokens_[n - 1].trim == TrimRefMode::None) {
      std::size_t before = n - 1;
      while (before > 0 && tokens_[before - 1].kind == TokenKind::Whitespace) {
        --before;
      }
      closes_area = before > 0 &&
                    (tokens_[before - 1].kind == TokenKind::CellRef || tokens_[before - 1].kind == TokenKind::Ident);
    }
    if (closes_area) {
      return true;
    }
    // Otherwise the dot joins unless a bare A1 endpoint follows the `:`.
    std::size_t pos = colon + 1;
    while (pos < source_.size() && detail::IsFormulaWhitespace(source_[pos])) {
      ++pos;
    }
    std::size_t end = pos;
    while (end < source_.size()) {
      const char c = source_[end];
      if (c == '.' && end + 1 < source_.size() && source_[end + 1] == ':') {
        break;
      }
      if (c != '$' && !(static_cast<unsigned char>(c) >= 0x80) && !formula_prefix_is_ident_byte(c)) {
        break;
      }
      ++end;
    }
    if (end == pos || (end < source_.size() && (source_[end] == '!' || source_[end] == '['))) {
      return true;
    }
    const std::string_view run = source_.substr(pos, end - pos);
    // The dot stays with the operator only when both ends form a range: cell with cell, column with column.
    bool run_letters = false;
    bool anchored_letters = false;
    const bool right_cell = looks_like_cellref(run, &run_letters);
    // Before a `(` only a cell is the range's end, the range then being the callee (`A1.:B2(1)`).
    if (end < source_.size() && source_[end] == '(' && (!right_cell || is_cellref_shaped_function_name(run))) {
      return true;
    }
    if (run.size() >= 2 && run.front() == '$') {
      (void)looks_like_cellref(run.substr(1), &anchored_letters);
    }
    const bool right_column = run_letters || anchored_letters;
    bool head_letters = false;
    const bool head_cell = looks_like_cellref(head, &head_letters);
    return !(head_cell ? right_cell : right_column);
  };

  // True when the identifier run from `pos` ends at a `!`.
  const auto run_reaches_bang = [this](std::size_t pos) {
    while (pos < source_.size() && (static_cast<unsigned char>(source_[pos]) >= 0x80 ||
                                    formula_prefix_is_ident_byte(source_[pos]) || source_[pos] == '$')) {
      ++pos;
    }
    return pos < source_.size() && source_[pos] == '!';
  };

  // Optional leading `$` (only relevant if we end up being a CellRef).
  if (byte_pos_ < source_.size() && source_[byte_pos_] == '$') {
    advance_one();
  }

  while (byte_pos_ < source_.size()) {
    const unsigned char c = static_cast<unsigned char>(source_[byte_pos_]);
    if (c == '$') {
      // Accept at most one internal `$` between column and row.
      advance_one();
      continue;
    }
    if (c < 0x80) {
      // A cell or column endpoint stops before the `.:` of a trim operator; a
      // `.` inside a name (`Tax.Rate`) does not.
      if (c == '.' && byte_pos_ + 1 < source_.size() && source_[byte_pos_ + 1] == ':') {
        const std::string_view head(source_.data() + start, byte_pos_ - start);
        bool letters_only = false;
        bool anchored_letters = false;
        if (head.size() >= 2 && head.front() == '$') {
          (void)looks_like_cellref(head.substr(1), &anchored_letters);
        }
        if (looks_like_cellref(head, &letters_only) || letters_only || anchored_letters) {
          if (!joins_unformed_leading_dot(head)) {
            break;
          }
        }
      }
      // `.` separates the columns of an array constant in a locale that says so.
      if (c == '.' && brace_depth_ > 0 && opts_.locale != nullptr && opts_.locale->array_column_separator == '.') {
        break;
      }
      // A sheet qualifier never carries a `?` (`Zq?!A1` is refused), so the run ends before it there.
      if (c == '?' && run_reaches_bang(byte_pos_)) {
        break;
      }
      if (formula_prefix_is_ident_byte(static_cast<char>(c))) {
        advance_one();
        continue;
      }
      break;
    }
    // Multi-byte: decode the whole codepoint and reject sentinels that are
    // not legitimately identifier-eligible (U+FEFF BOM, U+3000 full-width
    // space). Every other codepoint >= 0x80 is accepted as ident-eligible.
    const CodepointInfo info = peek_codepoint(byte_pos_);
    if (!info.valid) {
      break;
    }
    if (info.codepoint == kBomCodepoint || info.codepoint == kIdeographicSpaceCodepoint) {
      break;
    }
    advance_one();
  }

  // A lead byte that starts no decodable codepoint — a truncated or
  // otherwise malformed UTF-8 sequence — leaves the loop above having
  // consumed nothing. Emitting a zero-width token here would hand control
  // back to the dispatcher with `byte_pos_` unmoved, and since the same
  // byte still classifies as an identifier start the pair would spin
  // forever, appending empty tokens until the process runs out of memory.
  // Consume the byte as unclassifiable instead, which is how the dispatcher
  // treats every other byte it cannot begin a token with.
  if (byte_pos_ == start) {
    advance_one();
    record_error(LexerErrorCode::InvalidCharacter, start);
    return;
  }

  std::string_view run(source_.data() + start, byte_pos_ - start);

  // Classify: CellRef first, then Bool, otherwise Ident.
  bool letters_only = false;
  if (looks_like_cellref(run, &letters_only)) {
    emit(TokenKind::CellRef, start);
    last_anchor_tail_end_byte_ = byte_pos_;
    return;
  }

  bool b = false;
  if (is_bool_name(run, &b)) {
    emit(TokenKind::Bool, start).boolean = b;
    return;
  }

  // Absolute whole-column anchor: `$A` (a single leading `$` followed by a
  // valid column-letters run and nothing else) is the endpoint of an
  // absolute whole-column reference such as `$A:$A` / `$A:$C`. Emit it as an
  // Ident so the parser's whole-column path (which decodes the `$` via
  // `decode_column_letters`) can pair it across the `:`. A standalone `$A`
  // then parses as a NameRef and resolves to #NAME?, which is acceptable for
  // that malformed lone form. `A$`, `$A$`, and multi-`$` runs stay Invalid.
  if (run.size() >= 2 && run.front() == '$' && run.back() != '$') {
    if (detail::DecodeColumnLetters(run.substr(1)) != 0) {
      emit(TokenKind::Ident, start);
      return;
    }
  }

  // A run that contains `$` but did not classify as a CellRef (or the one
  // absolute whole-column form above) is neither a legal name nor a valid
  // reference. In particular this rejects repeated anchors such as `A$$1`;
  // treating those as identifiers silently defers a syntax error to #NAME?.
  if (run.find('$') != std::string_view::npos) {
    emit(TokenKind::Invalid, start);
    record_error(LexerErrorCode::InvalidReference, start);
    return;
  }

  emit(TokenKind::Ident, start);
  // A defined name or a LET binding can anchor a spill (`Anchor#`,
  // `LET(x, A4, SUM(x#))`), so an identifier arms the operator too.
  last_anchor_tail_end_byte_ = byte_pos_;
}

bool Tokenizer::try_scan_local_sheet_qualifier() {
  const std::size_t start = byte_pos_;
  const std::size_t len = detail::BareQualifierRunLength(source_, start);
  const std::size_t end = start + len;
  if (len == 0 || end >= source_.size()) {
    return false;
  }
  const std::string_view run = source_.substr(start, len);
  bool b = false;
  if (is_bool_name(run, &b)) {
    return false;
  }
  if (source_[end] != '!') {
    // `X:Y!`: the run is a 3-D span's first sheet unless it is cell-shaped
    // or the second sheet opens with a digit.
    if (source_[end] != ':') {
      return false;
    }
    const std::size_t second_len = detail::BareQualifierRunLength(source_, end + 1);
    const std::size_t second_end = end + 1 + second_len;
    bool letters_only = false;
    // A cell or column endpoint with one `.` is the name Excel reads before `.:`, not a sheet.
    bool stem_letters_only = false;
    const bool endpoint_dot =
        run.size() >= 2 && run.back() == '.' &&
        (looks_like_cellref(run.substr(0, run.size() - 1), &stem_letters_only) || stem_letters_only);
    if (second_len == 0 || second_end >= source_.size() || source_[second_end] != '!' ||
        strings::is_ascii_digit(source_[end + 1]) || looks_like_cellref(run, &letters_only) || endpoint_dot) {
      return false;
    }
  }
  mark_start();
  advance_to(end);
  emit(TokenKind::Ident, start);
  last_anchor_tail_end_byte_ = byte_pos_;
  return true;
}

bool Tokenizer::try_scan_external_qualifier() {
  const std::size_t start = byte_pos_;
  std::size_t pos = start + 1;
  const std::size_t book_len = detail::BareQualifierRunLength(source_, pos);
  pos += book_len;
  if (book_len == 0 || pos >= source_.size() || source_[pos] != ']') {
    return false;
  }
  ++pos;
  const std::size_t sheet_len = detail::ExternalSheetRunLength(source_, pos);
  pos += sheet_len;
  if (sheet_len == 0) {
    // `[book]!`: a book-scope name of a book with no workbook extension; a
    // decimal book stays `[0]!` punctuation.
    const std::string_view book = source_.substr(start + 1, book_len);
    if (pos >= source_.size() || source_[pos] != '!' || detail::IsAllAsciiDigits(book) ||
        detail::HasWorkbookExtension(book)) {
      return false;
    }
  } else if (pos < source_.size() && source_[pos] == ':') {
    const std::size_t end_len = detail::ExternalSheetRunLength(source_, pos + 1);
    if (end_len == 0) {
      return false;
    }
    pos += 1 + end_len;
  }
  if (pos >= source_.size() || source_[pos] != '!') {
    return false;
  }
  mark_start();
  advance_to(pos);
  emit(TokenKind::ExternalQualifier, start);
  return true;
}

bool Tokenizer::at_operand_start() const noexcept {
  if (tokens_.empty()) {
    return true;
  }
  switch (tokens_.back().kind) {
    case TokenKind::Whitespace:
    case TokenKind::LParen:
    case TokenKind::LBrace:
    case TokenKind::Comma:
    case TokenKind::Semicolon:
    case TokenKind::Colon:
    case TokenKind::Plus:
    case TokenKind::Minus:
    case TokenKind::Star:
    case TokenKind::Slash:
    case TokenKind::Caret:
    case TokenKind::Ampersand:
    case TokenKind::Eq:
    case TokenKind::NotEq:
    case TokenKind::Lt:
    case TokenKind::LtEq:
    case TokenKind::Gt:
    case TokenKind::GtEq:
    case TokenKind::At:
      return true;
    default:
      return false;
  }
}

void Tokenizer::scan_lt() {
  const std::size_t start = byte_pos_;
  mark_start();
  advance_one();  // '<'
  if (byte_pos_ < source_.size()) {
    const char next = source_[byte_pos_];
    if (next == '=') {
      advance_one();
      emit(TokenKind::LtEq, start);
      return;
    }
    if (next == '>') {
      advance_one();
      emit(TokenKind::NotEq, start);
      return;
    }
  }
  emit(TokenKind::Lt, start);
}

void Tokenizer::scan_colon() {
  const std::size_t start = byte_pos_;
  mark_start();
  const bool leading = source_[byte_pos_] == '.';
  if (leading) {
    advance_one();
  }
  advance_one();  // ':'
  // `:.` only before a reference endpoint (`A1:.A10`, `1:.1`, `A:.$A`), spaces allowed between.
  bool trailing = false;
  if (byte_pos_ < source_.size() && source_[byte_pos_] == '.') {
    // Whitespace after the `.` stays its own token; only the `.` is consumed.
    std::size_t probe = byte_pos_ + 1;
    while (probe < source_.size() && detail::IsFormulaWhitespace(source_[probe])) {
      ++probe;
    }
    if (probe < source_.size()) {
      const char next = source_[probe];
      if (strings::is_ascii_alpha(next) || strings::is_ascii_digit(next) || next == '$') {
        trailing = true;
        advance_one();
      }
    }
  }
  emit(TokenKind::Colon, start);
  tokens_.back().trim = leading && trailing ? TrimRefMode::Both
                        : leading           ? TrimRefMode::Leading
                        : trailing          ? TrimRefMode::Trailing
                                            : TrimRefMode::None;
}

void Tokenizer::scan_gt() {
  const std::size_t start = byte_pos_;
  mark_start();
  advance_one();  // '>'
  if (byte_pos_ < source_.size() && source_[byte_pos_] == '=') {
    advance_one();
    emit(TokenKind::GtEq, start);
    return;
  }
  emit(TokenKind::Gt, start);
}

}  // namespace parser
}  // namespace formulon
