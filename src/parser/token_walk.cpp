#include "parser/token_walk.h"

#include <cstddef>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "parser/parser_detail.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "utils/formula_text.h"

namespace formulon {
namespace parser {
namespace detail {

[[gnu::noinline]] TokenWalk::TokenWalk(std::string_view formula)
    : source(formula), tokenizer(strip_formula_prefix(formula)), tokens(tokenizer.tokens()) {}

[[gnu::noinline]] bool TokenWalk::advance() noexcept {
  if (++i >= tokens.size() || tokens[i].kind == TokenKind::Eof) {
    return false;
  }
  const TokenKind kind = tokens[i].kind;
  if (kind == TokenKind::LBracket) {
    ++brackets;
  } else if (kind == TokenKind::RBracket && brackets > 0) {
    --brackets;
  } else if (brackets == 0 && kind == TokenKind::LBrace) {
    ++braces;
  } else if (brackets == 0 && kind == TokenKind::RBrace && braces > 0) {
    --braces;
  }
  return true;
}

[[gnu::noinline]] void TokenWalk::splice(std::size_t from, std::size_t to, std::string_view text) {
  out.append(source.substr(copied, from - copied));
  out.append(text);
  copied = to;
}

[[gnu::noinline]] std::string TokenWalk::finish() {
  out.append(source.substr(copied));
  return std::move(out);
}

namespace {

// True when `token` is a column endpoint (`c`, `$C`) of a whole-column range.
bool is_column_token(const Token& token) noexcept {
  if (token.kind != TokenKind::Ident) {
    return false;
  }
  std::string_view letters = token.lexeme;
  if (!letters.empty() && letters.front() == '$') {
    letters.remove_prefix(1);
  }
  return detail::DecodeColumnLetters(letters) != 0U;
}

}  // namespace

std::size_t previous_significant(const std::vector<Token>& tokens, std::size_t i) noexcept {
  for (std::size_t j = i; j > 0; --j) {
    if (tokens[j - 1].kind != TokenKind::Whitespace) {
      return j - 1;
    }
  }
  return i;
}

std::size_t next_significant(const std::vector<Token>& tokens, std::size_t i) noexcept {
  std::size_t j = i + 1;
  while (j + 1 < tokens.size() && tokens[j].kind == TokenKind::Whitespace) {
    ++j;
  }
  return j;
}

std::string_view qualifier_text(const Token& token) noexcept {
  return token.kind == TokenKind::SheetName ? token.text : token.lexeme;
}

bool is_column_endpoint(const std::vector<Token>& tokens, std::size_t i) noexcept {
  if (!is_column_token(tokens[i])) {
    return false;
  }
  const std::size_t prev = previous_significant(tokens, i);
  if (prev != i && tokens[prev].kind == TokenKind::Colon) {
    const std::size_t other = previous_significant(tokens, prev);
    if (other != prev && is_column_token(tokens[other])) {
      return true;
    }
  }
  const std::size_t next = next_significant(tokens, i);
  if (next < tokens.size() && tokens[next].kind == TokenKind::Colon) {
    const std::size_t other = next_significant(tokens, next);
    return other < tokens.size() && is_column_token(tokens[other]);
  }
  return false;
}

bool touches(const std::vector<Token>& tokens, std::size_t i, std::size_t j) noexcept {
  return j < tokens.size() && tokens[i].lexeme.data() + tokens[i].lexeme.size() == tokens[j].lexeme.data();
}

QualifiedTail qualified_tail(const std::vector<Token>& tokens, std::size_t bang) {
  const std::size_t next = bang + 1;
  if (!touches(tokens, bang, next)) {
    return QualifiedTail::kOther;
  }
  const bool opens = touches(tokens, next, next + 1) &&
                     (tokens[next + 1].kind == TokenKind::LParen || tokens[next + 1].kind == TokenKind::LBracket);
  switch (tokens[next].kind) {
    case TokenKind::CellRef:
      // A spill anchor (`A1#`) has no external form.
      return opens || (touches(tokens, next, next + 1) && tokens[next + 1].kind == TokenKind::Hash)
                 ? QualifiedTail::kOther
                 : QualifiedTail::kReference;
    case TokenKind::Number:
      return QualifiedTail::kReference;
    case TokenKind::Ident:
      if (opens) {
        return QualifiedTail::kOther;
      }
      return is_column_endpoint(tokens, next) ? QualifiedTail::kReference : QualifiedTail::kName;
    default:
      return QualifiedTail::kOther;
  }
}

}  // namespace detail
}  // namespace parser
}  // namespace formulon
