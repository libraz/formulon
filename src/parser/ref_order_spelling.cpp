//
// The respelling passes that order and quote reference spans: sheet spans
// written first-to-last, area corners in top-left / bottom-right order, and
// split sheet spans spelled for storage or display. See `literal_spelling.h`
// for the contract.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/literal_spelling.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "parser/token_walk.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {

using detail::next_significant;
using detail::qualified_tail;
using detail::QualifiedTail;
using detail::qualifier_text;
using detail::TokenWalk;
using detail::touches;

namespace {

// `qualifier` (`[book]first:last` or `path[book]first:last`, the book part
// optional) with the span written first-to-last, or empty when it is in order
// or names an end `order` does not know.
std::string ordered_qualifier(std::string_view qualifier, const SheetOrder& order) {
  std::string_view path;
  std::string_view book;
  std::string_view span = qualifier;
  const std::size_t open = qualifier.find('[');
  if (open != std::string_view::npos) {
    const std::size_t close = qualifier.find(']', open);
    if (close == std::string_view::npos) {
      return {};
    }
    path = qualifier.substr(0, open);
    book = qualifier.substr(open + 1, close - open - 1);
    span = qualifier.substr(close + 1);
  }
  const std::size_t colon = span.find(':');
  if (colon == std::string_view::npos) {
    return {};
  }
  const std::string_view first = span.substr(0, colon);
  const std::string_view last = span.substr(colon + 1);
  const std::size_t at_first = order.position(order.ctx, path, book, first);
  const std::size_t at_last = order.position(order.ctx, path, book, last);
  if (at_first == kUnknownSheet || at_last == kUnknownSheet || at_first <= at_last) {
    return {};
  }
  std::string out(qualifier.substr(0, qualifier.size() - span.size()));
  out.append(last).append(1, ':').append(first);
  return out;
}

// The local span `first:last` in tab order, quoted as a unit only when either
// sheet needs quotes; empty when `order` does not know an end.
std::string spelled_local_span(std::string_view first, std::string_view last, const SheetOrder& order) {
  const std::size_t at_first = order.position(order.ctx, {}, {}, first);
  const std::size_t at_last = order.position(order.ctx, {}, {}, last);
  if (at_first == kUnknownSheet || at_last == kUnknownSheet) {
    return {};
  }
  if (at_first > at_last) {
    std::swap(first, last);
  }
  std::string span(first);
  span.append(1, ':').append(last);
  std::string spelled;
  append_sheet_name_quoted_if(span, local_sheet_needs_quoting_a1(first) || local_sheet_needs_quoting_a1(last), spelled);
  return spelled;
}

}  // namespace

std::string order_sheet_spans(std::string_view formula, const SheetOrder& order) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  const auto replace = [&](const Token& from, const Token& to, std::string_view text) {
    walk.splice(walk.begin_of(from), walk.end_of(to), text);
  };
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    if (walk.brackets > 0) {
      continue;
    }
    // A quoted first sheet and a bare last one of this workbook: `'first':last!`.
    if (token.kind == TokenKind::SheetName && touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::Colon &&
        touches(tokens, i + 1, i + 2) && tokens[i + 2].kind == TokenKind::Ident && touches(tokens, i + 2, i + 3) &&
        tokens[i + 3].kind == TokenKind::Bang && qualified_tail(tokens, i + 3) != QualifiedTail::kName) {
      if (token.text.find('[') == std::string_view::npos) {
        const std::string spelled = spelled_local_span(token.text, tokens[i + 2].lexeme, order);
        if (!spelled.empty()) {
          replace(token, tokens[i + 2], spelled);
        }
      }
      continue;
    }
    // A bare local span: `first:last!`.
    if (token.kind == TokenKind::Ident && touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::Colon &&
        touches(tokens, i + 1, i + 2) && tokens[i + 2].kind == TokenKind::Ident && touches(tokens, i + 2, i + 3) &&
        tokens[i + 3].kind == TokenKind::Bang) {
      if (qualified_tail(tokens, i + 3) == QualifiedTail::kName) {
        continue;
      }
      std::string typed(token.lexeme);
      typed.append(1, ':').append(tokens[i + 2].lexeme);
      const std::string ordered = ordered_qualifier(typed, order);
      if (!ordered.empty()) {
        replace(token, tokens[i + 2], ordered);
      }
      continue;
    }
    // A bare external span `[book]first:last!`, or a quoted span of either kind.
    const bool quoted = token.kind == TokenKind::SheetName;
    if ((quoted || token.kind == TokenKind::ExternalQualifier) && touches(tokens, i, i + 1) &&
        tokens[i + 1].kind == TokenKind::Bang) {
      // A local span quoted as a unit: `'first:last'!`.
      const std::size_t colon = quoted ? token.text.find(':') : std::string_view::npos;
      if (colon != std::string_view::npos && token.text.find('[') == std::string_view::npos &&
          qualified_tail(tokens, i + 1) != QualifiedTail::kName) {
        const std::string spelled =
            spelled_local_span(token.text.substr(0, colon), token.text.substr(colon + 1), order);
        if (!spelled.empty() && spelled != token.lexeme) {
          replace(token, token, spelled);
        }
        continue;
      }
      const std::string ordered = ordered_qualifier(qualifier_text(token), order);
      if (ordered.empty()) {
        continue;
      }
      if (!quoted) {
        replace(token, token, ordered);
        continue;
      }
      std::string spelled;
      append_sheet_name_quoted_if(ordered, true, spelled);
      replace(token, token, spelled);
    }
  }
  return walk.finish();
}

namespace {

// One half of an area token: a column, a row or both, each with its own `$` and its text as written.
struct AreaHalf {
  std::string_view col;
  std::string_view row;
  std::uint32_t col_index = 0;
  std::uint64_t row_index = 0;
};

// `token` as one half of an area token of `kind` (`CellRef`, a column `Ident` or a row `Number`); false otherwise.
bool split_area_half(const Token& token, TokenKind kind, AreaHalf* half) {
  if (token.kind != kind) {
    return false;
  }
  const std::string_view text = token.lexeme;
  if (kind == TokenKind::Number) {
    const std::string_view digits = text.substr(!text.empty() && text.front() == '$' ? 1U : 0U);
    if (digits.empty() || digits.find_first_not_of("0123456789") != std::string_view::npos) {
      return false;
    }
    half->row = text;
    half->row_index = detail::DecodeDigitRunClamped(digits, a1::kMaxRows);
    return half->row_index != 0U && half->row_index <= a1::kMaxRows;
  }
  std::string_view letters;
  std::string_view digits;
  bool col_abs = false;
  bool row_abs = false;
  if (!detail::SplitA1Run(text, &letters, &digits, &col_abs, &row_abs) ||
      (kind == TokenKind::Ident) != digits.empty() || (kind == TokenKind::Ident && row_abs)) {
    return false;
  }
  const std::size_t col_len = letters.size() + (col_abs ? 1U : 0U);
  half->col = text.substr(0, col_len);
  half->row = text.substr(col_len);
  half->col_index = detail::DecodeColumnLetters(letters);
  half->row_index = digits.empty() ? 0U : detail::DecodeDigitRunClamped(digits, a1::kMaxRows);
  return half->col_index != 0U && half->row_index <= a1::kMaxRows && (digits.empty() || half->row_index != 0U);
}

// True when the token before `i` qualifies it with another book (`[1]S!`, `'[B.xlsx]S'!`).
bool qualified_by_another_book(const std::vector<Token>& tokens, std::size_t i) {
  if (i < 2U || tokens[i - 1U].kind != TokenKind::Bang || !touches(tokens, i - 1U, i)) {
    return false;
  }
  const Token& qualifier = tokens[i - 2U];
  return qualifier.kind == TokenKind::ExternalQualifier ||
         (qualifier.kind == TokenKind::SheetName && qualifier.text.find('[') != std::string_view::npos);
}

// The token before `i` that is not whitespace, or `tokens.size()` at the start.
std::size_t previous_solid(const std::vector<Token>& tokens, std::size_t i) noexcept {
  while (i > 0U) {
    --i;
    if (tokens[i].kind != TokenKind::Whitespace) {
      return i;
    }
  }
  return tokens.size();
}

// The names a LET or LAMBDA call opened by a `(` binds so far, or none for any other `(`.
struct BindingFrame {
  enum class Kind : std::uint8_t { kOther, kLet, kLambda } kind = Kind::kOther;
  std::size_t arg = 0;
  std::vector<std::string_view> names;
};

BindingFrame::Kind binder_kind(const Token& callee) noexcept {
  if (callee.kind != TokenKind::Ident) {
    return BindingFrame::Kind::kOther;
  }
  const std::string_view name = callee.lexeme.substr(callee.lexeme.rfind('.') + 1U);
  if (strings::case_insensitive_eq(name, kLetFn)) {
    return BindingFrame::Kind::kLet;
  }
  return strings::case_insensitive_eq(name, kLambdaFn) ? BindingFrame::Kind::kLambda : BindingFrame::Kind::kOther;
}

// True when `lexeme` is a name bound by one of the enclosing LET or LAMBDA calls in `frames`.
bool bound_by_enclosing(const std::vector<BindingFrame>& frames, std::string_view lexeme) noexcept {
  const std::string_view name = param_name_unprefixed(lexeme);
  for (const BindingFrame& frame : frames) {
    if (detail::ContainsParamName(frame.names, name)) {
      return true;
    }
  }
  return false;
}

bool ascii_alnum_or_dollar(char c) noexcept {
  return strings::is_ascii_alpha(c) || strings::is_ascii_digit(c) || c == '$';
}

// True when `c` may continue a longer token than the bare run beside a `:`.
bool joins_a_longer_token(char c) noexcept {
  return c == '.' || c == '_' || c == '\\' || static_cast<unsigned char>(c) >= 0x80U;
}

// Letters and digits of a bare `$`-marked A1 half, or false when `half` has another shape.
bool split_bare_half(std::string_view half, std::string_view* letters, std::string_view* digits) noexcept {
  std::size_t at = half.empty() || half[0] != '$' ? 0U : 1U;
  const std::size_t letters_at = at;
  while (at < half.size() && strings::is_ascii_alpha(half[at])) {
    ++at;
  }
  *letters = half.substr(letters_at, at - letters_at);
  at += at < half.size() && half[at] == '$' ? 1U : 0U;
  const std::size_t digits_at = at;
  while (at < half.size() && strings::is_ascii_digit(half[at])) {
    ++at;
  }
  *digits = half.substr(digits_at, at - digits_at);
  return at == half.size();
}

// `a` after `b` as a column (letters, case folded) or a row (digits), comparing shorter first.
bool axis_after(std::string_view a, std::string_view b, bool letters) noexcept {
  if (a.empty() || b.empty()) {
    return false;
  }
  if (!letters) {
    while (a.size() > 1U && a[0] == '0') {
      a.remove_prefix(1U);
    }
    while (b.size() > 1U && b[0] == '0') {
      b.remove_prefix(1U);
    }
  }
  if (a.size() != b.size()) {
    return a.size() > b.size();
  }
  for (std::size_t i = 0; i < a.size(); ++i) {
    const char x = letters ? static_cast<char>(a[i] & ~0x20) : a[i];
    const char y = letters ? static_cast<char>(b[i] & ~0x20) : b[i];
    if (x != y) {
      return x > y;
    }
  }
  return false;
}

// True when some `:` of `formula` may join a reversed area token: a byte scan, no tokenizing. A run that may belong
// to a longer token counts as a candidate.
bool may_hold_reversed_area(std::string_view formula) noexcept {
  for (std::size_t colon = formula.find(':'); colon != std::string_view::npos; colon = formula.find(':', colon + 1U)) {
    std::size_t left_end = colon;
    left_end -= left_end > 0U && formula[left_end - 1U] == '.' ? 1U : 0U;
    std::size_t left_begin = left_end;
    while (left_begin > 0U && ascii_alnum_or_dollar(formula[left_begin - 1U])) {
      --left_begin;
    }
    std::size_t right_begin = colon + 1U;
    right_begin += right_begin < formula.size() && formula[right_begin] == '.' ? 1U : 0U;
    std::size_t right_end = right_begin;
    while (right_end < formula.size() && ascii_alnum_or_dollar(formula[right_end])) {
      ++right_end;
    }
    if (left_begin == left_end || right_begin == right_end) {
      continue;
    }
    if ((left_begin > 0U && joins_a_longer_token(formula[left_begin - 1U])) ||
        (right_end < formula.size() && joins_a_longer_token(formula[right_end]))) {
      return true;
    }
    std::string_view left_letters;
    std::string_view left_digits;
    std::string_view right_letters;
    std::string_view right_digits;
    if (!split_bare_half(formula.substr(left_begin, left_end - left_begin), &left_letters, &left_digits) ||
        !split_bare_half(formula.substr(right_begin, right_end - right_begin), &right_letters, &right_digits)) {
      continue;
    }
    if (axis_after(left_letters, right_letters, true) || axis_after(left_digits, right_digits, false)) {
      return true;
    }
  }
  return false;
}

// `formula` with its area tokens ordered, or nullopt when none needs it, so a caller owning the text keeps it.
std::optional<std::string> reordered_area_corners(std::string_view formula) {
  if (!may_hold_reversed_area(formula)) {
    return std::nullopt;
  }
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  std::vector<BindingFrame> frames;
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    if (walk.brackets == 0 && walk.braces == 0) {
      if (token.kind == TokenKind::LParen) {
        const std::size_t callee = previous_solid(tokens, i);
        BindingFrame frame;
        if (callee < tokens.size() && touches(tokens, callee, i)) {
          frame.kind = binder_kind(tokens[callee]);
        }
        frames.push_back(std::move(frame));
      } else if (token.kind == TokenKind::RParen && !frames.empty()) {
        frames.pop_back();
      } else if (token.kind == TokenKind::Comma && !frames.empty()) {
        ++frames.back().arg;
      }
    }
    // A LET name stands alone in an even argument before a `,`; a LAMBDA parameter in any argument before one,
    // optional ones in brackets.
    if (token.kind == TokenKind::Ident && !frames.empty() && frames.back().kind != BindingFrame::Kind::kOther &&
        walk.brackets <= 1) {
      BindingFrame& frame = frames.back();
      const std::size_t before = previous_solid(tokens, i);
      const std::size_t after = next_significant(tokens, i);
      const bool optional = walk.brackets == 1 && frame.kind == BindingFrame::Kind::kLambda && before < tokens.size() &&
                            tokens[before].kind == TokenKind::LBracket && after < tokens.size() &&
                            tokens[after].kind == TokenKind::RBracket;
      const std::size_t opener = optional ? previous_solid(tokens, before) : before;
      const std::size_t closer = optional ? next_significant(tokens, after) : after;
      if ((walk.brackets == 0 || optional) && opener < tokens.size() &&
          (tokens[opener].kind == TokenKind::LParen || tokens[opener].kind == TokenKind::Comma) &&
          closer < tokens.size() && tokens[closer].kind == TokenKind::Comma &&
          (frame.kind == BindingFrame::Kind::kLambda || frame.arg % 2U == 0U)) {
        frame.names.push_back(param_name_unprefixed(token.lexeme));
      }
    }
    if (walk.brackets > 0 || walk.braces > 0 || i + 2U >= tokens.size() || !touches(tokens, i, i + 1U) ||
        tokens[i + 1U].kind != TokenKind::Colon || !touches(tokens, i + 1U, i + 2U)) {
      continue;
    }
    // `:` and the one-sided trim operators join an area token; `.:.` is not measured.
    const std::string_view op = tokens[i + 1U].lexeme;
    if (op != ":" && op != ":." && op != ".:") {
      continue;
    }
    // A later link of a `:` chain is a range operation.
    if (i > 0U && touches(tokens, i - 1U, i) && tokens[i - 1U].kind == TokenKind::Colon) {
      continue;
    }
    const TokenKind kind = token.kind;
    AreaHalf left;
    AreaHalf right;
    if ((kind != TokenKind::CellRef && kind != TokenKind::Ident && kind != TokenKind::Number) ||
        !split_area_half(token, kind, &left) || !split_area_half(tokens[i + 2U], kind, &right) ||
        qualified_by_another_book(tokens, i)) {
      continue;
    }
    // A column-shaped name bound by an enclosing LET or LAMBDA reads as that name.
    if (kind == TokenKind::Ident &&
        (bound_by_enclosing(frames, token.lexeme) || bound_by_enclosing(frames, tokens[i + 2U].lexeme))) {
      continue;
    }
    if (touches(tokens, i + 2U, i + 3U) &&
        (tokens[i + 3U].kind == TokenKind::LParen || tokens[i + 3U].kind == TokenKind::Bang)) {
      continue;
    }
    const bool swap_cols = left.col_index > right.col_index;
    const bool swap_rows = left.row_index > right.row_index;
    if (!swap_cols && !swap_rows) {
      continue;
    }
    if (swap_cols) {
      std::swap(left.col, right.col);
    }
    if (swap_rows) {
      std::swap(left.row, right.row);
    }
    std::string ordered;
    ordered.append(left.col).append(left.row).append(op);
    ordered.append(right.col).append(right.row);
    walk.splice(walk.begin_of(token), walk.end_of(tokens[i + 2U]), ordered);
  }
  if (walk.copied == 0) {
    return std::nullopt;
  }
  return walk.finish();
}

}  // namespace

std::string order_area_corners(std::string formula) {
  std::optional<std::string> ordered = reordered_area_corners(formula);
  return ordered ? std::move(*ordered) : std::move(formula);
}

namespace {

// Whether `sheet` is a sheet of this workbook spelled without a book or a span.
bool is_local_sheet(std::string_view sheet, const SheetOrder& order) {
  return sheet.find_first_of("[:") == std::string_view::npos &&
         order.position(order.ctx, {}, {}, sheet) != kUnknownSheet;
}

// Respells each quoted qualifier of this workbook that is not the right operand of `:` with only the quotes it needs,
// and each span whose last sheet is quoted on its own: the first keeps only the quotes it needs, and the last too
// unless `keep_last` is set or it names no sheet of this workbook.
std::string respell_split_spans(std::string_view formula, const SheetOrder& order, bool keep_last) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    const bool quoted_first = token.kind == TokenKind::SheetName;
    if (walk.brackets == 0 && quoted_first && touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::Bang) {
      const bool right_operand = i > 0 && tokens[i - 1].kind == TokenKind::Colon && touches(tokens, i - 1, i);
      if (!right_operand && qualified_tail(tokens, i + 1) != QualifiedTail::kName &&
          is_local_sheet(token.text, order) && !local_sheet_needs_quoting_a1(token.text)) {
        walk.replace(token, std::string(token.text));
      }
      continue;
    }
    if (walk.brackets > 0 || (!quoted_first && token.kind != TokenKind::Ident) || !touches(tokens, i, i + 1) ||
        tokens[i + 1].kind != TokenKind::Colon || !touches(tokens, i + 1, i + 2) ||
        tokens[i + 2].kind != TokenKind::SheetName || !touches(tokens, i + 2, i + 3) ||
        tokens[i + 3].kind != TokenKind::Bang || qualified_tail(tokens, i + 3) == QualifiedTail::kName) {
      continue;
    }
    const std::string_view first = quoted_first ? token.text : token.lexeme;
    const std::string_view last = tokens[i + 2].text;
    if (!is_local_sheet(first, order)) {
      continue;
    }
    // A last end in another book (a missing sheet loads as one) keeps its spelling; the first drops needless quotes.
    if (!is_local_sheet(last, order)) {
      if (quoted_first && last.find(':') == std::string_view::npos && !local_sheet_needs_quoting_a1(first)) {
        walk.replace(token, std::string(first));
      }
      continue;
    }
    std::string spelled;
    append_sheet_name_quoted_if(first, local_sheet_needs_quoting_a1(first), spelled);
    spelled.append(1, ':');
    if (keep_last) {
      spelled.append(tokens[i + 2].lexeme);
    } else {
      append_sheet_name_quoted_if(last, local_sheet_needs_quoting_a1(last), spelled);
    }
    if (spelled != formula.substr(walk.begin_of(token), walk.end_of(tokens[i + 2]) - walk.begin_of(token))) {
      walk.splice(walk.begin_of(token), walk.end_of(tokens[i + 2]), spelled);
    }
  }
  return walk.finish();
}

}  // namespace

std::string unquote_loaded_qualifiers(std::string_view formula, const SheetOrder& order) {
  return respell_split_spans(formula, order, /*keep_last=*/true);
}

std::string display_split_spans(std::string_view formula, const SheetOrder& order) {
  return respell_split_spans(formula, order, /*keep_last=*/false);
}

}  // namespace parser
}  // namespace formulon
