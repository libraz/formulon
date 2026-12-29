//
// Token pre-filter (layout-whitespace stripping, cell-shaped function-name
// reclassification) and the free-function entry points over `Parser`.

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

#include "parser/ast.h"
#include "parser/lexer_error.h"
#include "parser/parse_error.h"
#include "parser/parser.h"
#include "parser/parser_detail.h"
#include "parser/token.h"
#include "utils/arena.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace parser {
namespace detail {

ParseErrorCode PromoteLexerCode(LexerErrorCode lc) noexcept {
  switch (lc) {
    case LexerErrorCode::InvalidCharacter:
      return ParseErrorCode::LexerInvalidCharacter;
    case LexerErrorCode::UnterminatedString:
      return ParseErrorCode::LexerUnterminatedString;
    case LexerErrorCode::UnterminatedSheetQuote:
      return ParseErrorCode::LexerUnterminatedSheetQuote;
    case LexerErrorCode::InvalidNumberLiteral:
      return ParseErrorCode::LexerInvalidNumberLiteral;
    case LexerErrorCode::InvalidErrorLiteral:
      return ParseErrorCode::LexerInvalidErrorLiteral;
    case LexerErrorCode::InvalidEscape:
      return ParseErrorCode::LexerInvalidEscape;
    case LexerErrorCode::InvalidReference:
      return ParseErrorCode::LexerInvalidReference;
    case LexerErrorCode::ExcessiveLength:
      return ParseErrorCode::LexerExcessiveLength;
  }
  return ParseErrorCode::LexerInvalidCharacter;
}

// Drops layout whitespace from `raw` into `tokens`, keeping runs that can be an
// intersection operator, then reclassifies cell-shaped function names.
void FilterWhitespaceTokens(const std::vector<Token>& raw, std::vector<Token>& tokens) {
  tokens.reserve(raw.size());
  // `RefCandidate` includes structurally reference-shaped token kinds: bare
  // cell refs, identifiers (which may resolve to a defined name or, when
  // followed by `(`, a reference-returning call), a closing paren (which
  // terminates a parenthesised reference or function call), a closing
  // bracket (which terminates a structured reference), and a number (the
  // whole-row form `2:2` begins and ends with a Number, so an intersect
  // operand like `B:B 2:2` brackets the whitespace with Number on the
  // right). The Pratt parser ultimately decides whether the AST shape
  // allows the intersection: a bare-literal operand is re-rejected there,
  // so admitting Number here only widens the conservative candidate set.
  auto is_ref_left_candidate = [](TokenKind k) noexcept {
    return k == TokenKind::CellRef || k == TokenKind::Ident || k == TokenKind::SheetName || k == TokenKind::RParen ||
           k == TokenKind::RBracket || k == TokenKind::Number || k == TokenKind::Hash;
  };
  // `RParen` / `RBracket` are deliberately absent here even though they are
  // reference-shaped on the left: an intersection RHS is an expression, and
  // neither token can ever start one. Admitting them made a trailing space
  // before a closing paren or bracket (`SUM(A1 )`, `SUM(A1:A10 )`) retain
  // the whitespace as a candidate operator; the Pratt loop then tried to
  // parse an RHS starting at `)`/`]`, produced an error/placeholder node,
  // and wrapped the bare reference in a spurious IntersectOp -- turning a
  // formula real Excel accepts into #NAME?.
  auto is_ref_right_candidate = [](TokenKind k) noexcept {
    return k == TokenKind::CellRef || k == TokenKind::Ident || k == TokenKind::SheetName || k == TokenKind::LParen ||
           k == TokenKind::Number || k == TokenKind::ExternalQualifier;
  };
  // A `[` opens an intersection RHS only as a workbook-index name qualifier
  // (`A1:A5 [0]!Rng`); any other bracket belongs to a structured reference.
  auto is_book_qualifier_at = [&raw](std::size_t j) noexcept {
    return j + 3 < raw.size() &&
           detail::IsBookIndexQualifier(raw[j].kind, raw[j + 1].kind, raw[j + 2].kind, raw[j + 3].kind);
  };
  // A deleted operand (`A1:B5 #REF!`) is still an operand; no other error is.
  auto is_ref_error = [](const Token& t) noexcept {
    return t.kind == TokenKind::ErrorLiteral && t.error_code == ErrorCode::Ref;
  };
  // Walk `raw` with a sliding window over the most recent non-whitespace
  // token and the next non-whitespace token after each whitespace run. If
  // both bracket the whitespace as reference-shaped, keep it; otherwise drop.
  for (std::size_t i = 0; i < raw.size(); ++i) {
    const Token& t = raw[i];
    if (t.kind != TokenKind::Whitespace) {
      tokens.push_back(t);
      continue;
    }
    // Find the next non-whitespace token after this run.
    TokenKind next_kind = TokenKind::Eof;
    bool next_operand = false;
    for (std::size_t j = i + 1; j < raw.size(); ++j) {
      if (raw[j].kind != TokenKind::Whitespace) {
        next_kind = raw[j].kind;
        next_operand = is_ref_right_candidate(next_kind) || is_book_qualifier_at(j) || is_ref_error(raw[j]);
        break;
      }
    }
    // A qualifier is glued to its `!` (`Data !A1` is no reference), so a
    // space before a `!` is kept for the parser to reject.
    if (next_kind == TokenKind::Bang) {
      tokens.push_back(t);
      continue;
    }
    // Find the previous non-whitespace token already pushed onto `tokens`.
    TokenKind prev_kind = tokens.empty() ? TokenKind::Eof : tokens.back().kind;
    // A cell-shaped token followed by a spaced opening parenthesis is
    // ambiguous at the token level: `LOG10 (100)` is a function call, while
    // `A1 (B1:C5)` and `A1:A3 (B1:D1)` are Excel's intersection operator.
    // Only a lexeme that is genuinely a function name takes the call
    // reading; every other cell-shaped lexeme keeps the whitespace so the
    // Pratt loop can promote it to an intersection. A cell-shaped token
    // closing a range tail is never a function name either way.
    const bool cellref_call_space = next_kind == TokenKind::LParen && prev_kind == TokenKind::CellRef &&
                                    is_cellref_shaped_function_name(tokens.back().lexeme) &&
                                    (tokens.size() < 2 || tokens[tokens.size() - 2].kind != TokenKind::Colon);
    const bool prev_operand = is_ref_left_candidate(prev_kind) || (!tokens.empty() && is_ref_error(tokens.back()));
    if (prev_operand && next_operand && !cellref_call_space) {
      tokens.push_back(t);
    }
    // Otherwise: drop. Subsequent iterations resume on the next token.
  }

  // A cell-shaped token followed by `(` is a function name only when it is
  // one (`LOG10(100)`); any other, and every sheet-qualified one
  // (`Sheet1!LOG10(100)`), is a cell reference invoked as a callee, which
  // Excel accepts and evaluates to #REF! (`A1(1)`).
  for (std::size_t i = 0; i + 1 < tokens.size(); ++i) {
    if (tokens[i].kind != TokenKind::CellRef || tokens[i + 1].kind != TokenKind::LParen)
      continue;
    if (i > 0 && tokens[i - 1].kind == TokenKind::Bang)
      continue;
    if (!is_cellref_shaped_function_name(tokens[i].lexeme))
      continue;
    tokens[i].kind = TokenKind::Ident;
  }
}

}  // namespace detail

AstNode* parse_strict(std::string_view src, Arena& arena) {
  return parse_strict(src, arena, ParserOptions{});
}

AstNode* parse_strict(std::string_view src, Arena& arena, ParserOptions opts) {
  Parser parser(src, arena, opts);
  AstNode* root = parser.parse();
  if (root == nullptr || !parser.errors().empty()) {
    return nullptr;
  }
  return root;
}

AstNode* parse_entry_with_diagnostics(std::string_view src, Arena& arena, ParseFailure* out, ParserOptions opts) {
  Parser parser(src, arena, opts);
  AstNode* root = parser.parse();
  if (root != nullptr && parser.errors().empty()) {
    return root;
  }
  ParseFailure failure;
  if (src.empty()) {
    failure.code = ParseErrorCode::ExpectedExpression;
  } else if (!parser.errors().empty()) {
    failure.code = parser.errors().front().code;
    failure.range = parser.errors().front().range;
  } else {
    // Arena exhaustion before any diagnostic: blame the whole text.
    failure.range.end = utf16_units_in(src);
  }
  failure.message = default_message(failure.code);
  *out = failure;
  return nullptr;
}

bool formula_references_other_sheet(std::string_view formula, std::string_view own_sheet,
                                    const std::vector<std::string>* sheet_list) {
  if (formula.empty()) {
    return false;
  }
  Arena arena;
  const AstNode* root = parse_strict(formula, arena);
  return root != nullptr && references_other_sheet(*root, own_sheet, sheet_list);
}

}  // namespace parser
}  // namespace formulon
