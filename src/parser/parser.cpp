//
// Implementation of the Pratt parser. Driven by a single `Tokenizer` pass;
// whitespace tokens are stripped during ingest. A leading `=` (Excel
// formula prefix) is consumed if it sits at the very start.
//
// Operator binding-power scheme (higher = tighter):
//
//   Postfix `(`            95   (immediately-invoked LAMBDA / curried call)
//   Postfix `#`            90   (spilled-range; only valid on a single Ref)
//   Range `:`              80   (left-assoc binary)
//   Space intersect        75   (left-assoc binary; only between ref operands)
//   Prefix unary `+`/`-`   70
//   Prefix `@`              65   (implicit-intersection; see `parser_detail.h`)
//   Postfix `%`             60
//   Power `^`               50   (left-assoc binary — repeated `^` evaluates
//                                left-to-right, matching Excel 365)
//   `*` `/`                 40
//   Binary `+` `-`          30
//   Concat `&`              20
//   Comparisons             10
//
// Right-associativity is implemented by recursing the RHS at the same
// binding power (`min_bp = bp`), left-associativity at `min_bp = bp + 1`.
// Every binary operator above is left-associative; none currently uses
// `min_bp = bp`.
//
// Error recovery: every `parse_expression` call accepts a `SyncContext`
// describing the syntactic frame it lives in. On error we
// record a diagnostic, skip tokens up to the next sync token (paying
// attention to nested `(` `[` `{`), and substitute an `ErrorPlaceholder`
// for the failed subtree so siblings continue to parse. The parser stops
// entirely once the error-count cap is reached or the recursion-depth
// limit is exceeded.
//
// Source layout: this TU owns the parser entry point, the Pratt expression
// loop, atom dispatch, and the panic-mode plumbing. Per-atom helpers live in
// `parser_atoms.cpp`; cell-ref decoding and sheet-qualified refs live in
// `parser_reference.cpp`; LET / LAMBDA special forms live in
// `parser_let_lambda.cpp`.

#include "parser/parser.h"

#include <cstdint>
#include <string_view>
#include <vector>

#include "parser/ast.h"
#include "parser/lexer_error.h"
#include "parser/parse_error.h"
#include "parser/parse_status.h"
#include "parser/parser_detail.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "utils/arena.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace parser {

using detail::kBpAddSub;
using detail::kBpComparison;
using detail::kBpConcat;
using detail::kBpIntersect;
using detail::kBpMulDiv;
using detail::kBpPostfixCall;
using detail::kBpPostfixHash;
using detail::kBpPostfixPercent;
using detail::kBpPow;
using detail::kBpRange;
using detail::SpanRange;

namespace {

// Returns the binary binding-power for a token, or 0 if it is not a binary
// operator at the parser level. `right_bp` receives the precedence to use for
// the recursive RHS parse (left-assoc -> bp+1, right-assoc -> bp).
int InfixBindingPower(TokenKind kind, int* right_bp) noexcept {
  switch (kind) {
    case TokenKind::Colon:
      *right_bp = kBpRange + 1;
      return kBpRange;
    case TokenKind::Whitespace:
      // Excel's space-as-intersection operator. Only the whitespace tokens
      // that sit between two reference-shaped tokens reach this point; the
      // retention pass in `Parser::parse()` strips every other run.
      *right_bp = kBpIntersect + 1;
      return kBpIntersect;
    case TokenKind::Caret:
      // Left-assoc: Excel evaluates a chain of `^` left-to-right
      // (`2^3^2` -> `(2^3)^2` -> 64), unlike most languages' right-assoc `^`.
      *right_bp = kBpPow + 1;
      return kBpPow;
    case TokenKind::Star:
    case TokenKind::Slash:
      *right_bp = kBpMulDiv + 1;
      return kBpMulDiv;
    case TokenKind::Plus:
    case TokenKind::Minus:
      *right_bp = kBpAddSub + 1;
      return kBpAddSub;
    case TokenKind::Ampersand:
      *right_bp = kBpConcat + 1;
      return kBpConcat;
    case TokenKind::Eq:
    case TokenKind::NotEq:
    case TokenKind::Lt:
    case TokenKind::LtEq:
    case TokenKind::Gt:
    case TokenKind::GtEq:
      *right_bp = kBpComparison + 1;
      return kBpComparison;
    default:
      return 0;
  }
}

bool is_range_endpoint_kind(NodeKind kind) noexcept {
  // IntersectOp / UnionOp: a parenthesised intersection or union is itself
  // reference-shaped and can close a `:` range (`(A1:B2 B1:C3):D4`,
  // `(A1 B1):C3`) -- the same shapes the whitespace-intersection operand
  // check just above already admits on both its LHS and RHS. The XLSB Ptg
  // decoder can already build a PtgRange over a PtgIsect/PtgUnion operand
  // (make_range_op called on the make_intersect_op / make_union_op result
  // with no shape restriction), so the text parser rejecting the same AST
  // on reparse would break format_formula's round-trip promise for an AST
  // shape the project's own reader can construct.
  // LetBinding / LambdaCall / ImplicitIntersection: a LET, a lambda call and
  // an `@` may stand for a reference (`A9:LET(a,A2:A4,a)`, `A9:@A2:A4`), which
  // the evaluator decides as it does for a `Call`.
  // ExternalRef: Excel stores a name before another book's reference (`Data:'[1]Nope'!A1`), and
  // the XLSB decoder builds that PtgRange.
  return kind == NodeKind::Ref || kind == NodeKind::NameRef || kind == NodeKind::ExternalRef ||
         kind == NodeKind::StructuredRef || kind == NodeKind::RangeOp || kind == NodeKind::Call ||
         kind == NodeKind::ErrorPlaceholder || kind == NodeKind::IntersectOp || kind == NodeKind::UnionOp ||
         kind == NodeKind::Ref3D || kind == NodeKind::LetBinding || kind == NodeKind::LambdaCall ||
         kind == NodeKind::ImplicitIntersection;
}

// Decrements the parse depth counter when it leaves scope.
struct DepthScope {
  explicit DepthScope(std::uint32_t& depth) noexcept : depth_(depth) {}
  ~DepthScope() { --depth_; }
  DepthScope(const DepthScope&) = delete;
  DepthScope& operator=(const DepthScope&) = delete;

 private:
  std::uint32_t& depth_;
};

// A node that can stand on either side of a `:`.
bool IsRangeOperand(const AstNode& node) noexcept {
  return is_range_endpoint_kind(node.kind()) || is_self_book_name_ref(node);
}

// Whether an `(` after `node` can open a LambdaCall: a lambda, a call result,
// a sheet-, self-book- or other-book-qualified name, or a cell/area/union/intersection callee.
bool IsCallableLhs(const AstNode& node) noexcept {
  const NodeKind lk = node.kind();
  const bool sheet_name = (lk == NodeKind::NameRef && !node.as_name_sheet().empty()) || is_self_book_name_ref(node) ||
                          is_book_scope_external_name(node);
  // A cell or, parenthesised, an area, union or intersection invoked as a callee; Excel yields #REF!.
  auto is_cell = [](const AstNode& n) {
    return n.kind() == NodeKind::Ref && !n.as_ref().is_full_col && !n.as_ref().is_full_row;
  };
  const bool cell_callee = is_cell(node) || lk == NodeKind::UnionOp || lk == NodeKind::IntersectOp ||
                           (lk == NodeKind::RangeOp && node.as_range_arity() == 2U &&
                            is_cell(node.as_range_operand(0)) && is_cell(node.as_range_operand(1)));
  return lk == NodeKind::Lambda || lk == NodeKind::LambdaCall || lk == NodeKind::Call || sheet_name || cell_callee;
}

// Maps a binary token kind to its `BinOp` enum value.
BinOp TokenToBinOp(TokenKind kind) noexcept {
  switch (kind) {
    case TokenKind::Plus:
      return BinOp::Add;
    case TokenKind::Minus:
      return BinOp::Sub;
    case TokenKind::Star:
      return BinOp::Mul;
    case TokenKind::Slash:
      return BinOp::Div;
    case TokenKind::Caret:
      return BinOp::Pow;
    case TokenKind::Ampersand:
      return BinOp::Concat;
    case TokenKind::Eq:
      return BinOp::Eq;
    case TokenKind::NotEq:
      return BinOp::NotEq;
    case TokenKind::Lt:
      return BinOp::Lt;
    case TokenKind::LtEq:
      return BinOp::LtEq;
    case TokenKind::Gt:
      return BinOp::Gt;
    case TokenKind::GtEq:
      return BinOp::GtEq;
    default:
      return BinOp::Add;  // unreachable: caller checks InfixBindingPower first.
  }
}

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
           k == TokenKind::RBracket || k == TokenKind::Number;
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
    bool next_book_qualifier = false;
    for (std::size_t j = i + 1; j < raw.size(); ++j) {
      if (raw[j].kind != TokenKind::Whitespace) {
        next_kind = raw[j].kind;
        next_book_qualifier = is_book_qualifier_at(j);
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
    if (is_ref_left_candidate(prev_kind) && (is_ref_right_candidate(next_kind) || next_book_qualifier) &&
        !cellref_call_space) {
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

ParseError MakeParseError(ParseErrorCode code, TextRange range, std::string_view offending) {
  ParseError e;
  e.code = code;
  e.range = range;
  e.message = std::string_view(default_message(code));
  e.offending_token = offending;
  return e;
}

}  // namespace

// ---------------------------------------------------------------------------
// Construction
// ---------------------------------------------------------------------------

Parser::Parser(std::string_view source, Arena& arena, ParserOptions opts) noexcept
    : source_(source), arena_(arena), opts_(opts) {
  sentinel_eof_.kind = TokenKind::Eof;
}

// ---------------------------------------------------------------------------
// Token cursor helpers
// ---------------------------------------------------------------------------

TokenKind Parser::peek_kind() const noexcept {
  return peek().kind;
}

TokenKind Parser::peek_kind_at(std::size_t offset) const noexcept {
  return peek_at(offset).kind;
}

std::size_t Parser::matching_rbracket_offset(std::size_t lbracket_offset) const noexcept {
  std::size_t depth = 1;
  for (std::size_t i = lbracket_offset + 1;; ++i) {
    const TokenKind k = peek_kind_at(i);
    if (k == TokenKind::Eof) {
      return 0;
    }
    if (k == TokenKind::LBracket) {
      ++depth;
    } else if (k == TokenKind::RBracket && --depth == 0) {
      return i;
    }
  }
}

const Token& Parser::peek() const noexcept {
  return peek_at(0);
}

const Token& Parser::peek_at(std::size_t offset) const noexcept {
  if (pos_ + offset >= tokens_.size()) {
    return sentinel_eof_;
  }
  return tokens_[pos_ + offset];
}

const Token& Parser::advance() noexcept {
  const Token& t = peek();
  if (pos_ < tokens_.size()) {
    ++pos_;
  }
  return t;
}

void Parser::record_error(ParseErrorCode code, TextRange range) {
  record_error_with_token(code, range, std::string_view{});
}

void Parser::record_error_with_token(ParseErrorCode code, TextRange range, std::string_view offending) {
  if (bailed_) {
    return;
  }
  // Cap check happens *before* appending the real error: the budget
  // reserves one slot for the `TooManyErrors` sentinel, so at most
  // `max_error_count - 1` real diagnostics are ever recorded. Checking
  // first (rather than appending unconditionally and capping after) is
  // what keeps `errors_.size() <= max_error_count` true even at the
  // `max_error_count == 1` edge, where zero real diagnostics are
  // recorded and the sentinel alone occupies the single slot.
  if (opts_.max_error_count > 0 && errors_.size() + 1 >= opts_.max_error_count) {
    errors_.push_back(MakeParseError(ParseErrorCode::TooManyErrors, range, std::string_view{}));
    bailed_ = true;
    return;
  }

  errors_.push_back(MakeParseError(code, range, offending));
}

void Parser::promote_lexer_errors(const std::vector<LexerError>& lex_errors) {
  for (const auto& le : lex_errors) {
    if (bailed_) {
      return;
    }
    record_error(PromoteLexerCode(le.code), le.range);
  }
}

void Parser::skip_to_sync(SyncContext ctx) noexcept {
  // Track nesting so that, e.g., `SUM(BAD(1,2,3), 4)` does not sync on the
  // inner commas while we are recovering inside the outer call's first arg.
  std::uint32_t depth = 0;
  while (true) {
    const TokenKind k = peek_kind();
    if (k == TokenKind::Eof) {
      return;
    }
    if (depth == 0) {
      switch (ctx) {
        case SyncContext::TopLevel:
          break;  // only Eof terminates.
        case SyncContext::Paren:
          if (k == TokenKind::RParen) {
            return;
          }
          break;
        case SyncContext::CallArg:
          if (k == TokenKind::Comma || k == TokenKind::RParen) {
            return;
          }
          break;
        case SyncContext::ArrayElem:
          if (k == TokenKind::Comma || k == TokenKind::Semicolon || k == TokenKind::RBrace) {
            return;
          }
          break;
      }
    }
    // Update nesting before consuming.
    if (k == TokenKind::LParen || k == TokenKind::LBrace || k == TokenKind::LBracket) {
      ++depth;
    } else if (k == TokenKind::RParen || k == TokenKind::RBrace || k == TokenKind::RBracket) {
      if (depth > 0) {
        --depth;
      }
    }
    advance();
  }
}

AstNode* Parser::make_recovery_placeholder(TextRange range) {
  AstNode* placeholder = make_error_placeholder(arena_);
  if (placeholder != nullptr) {
    placeholder->set_range(range);
  }
  return placeholder;
}

AstNode* Parser::recover_with_placeholder(ParseErrorCode code, const Token& tok, SyncContext ctx) {
  record_error_with_token(code, tok.range, tok.lexeme);
  skip_to_sync(ctx);
  return make_recovery_placeholder(tok.range);
}

// ---------------------------------------------------------------------------
// Top-level parse
// ---------------------------------------------------------------------------

AstNode* Parser::parse() {
  if (parsed_) {
    return root_;
  }
  parsed_ = true;

  // Drive the tokenizer and pre-filter whitespace into `tokens_`. Most
  // whitespace runs are pure layout and should be dropped, but Excel uses a
  // space character as the binary intersection operator when it sits between
  // two reference-shaped operands (e.g. `A1:C3 B2:D4`). We retain those
  // whitespace tokens so the Pratt loop can promote them via
  // `InfixBindingPower(TokenKind::Whitespace, ...)`. The candidate set here
  // is intentionally conservative -- it is shape-based and therefore admits
  // false positives like `1 2`; the LHS-shape guard in `parse_expression`
  // re-validates that the left operand is reference-shaped before consuming
  // the whitespace as an operator, so non-reference noise still degrades to
  // a normal whitespace strip.
  TokenizerOptions tokenizer_opts;
  tokenizer_opts.max_formula_length_utf16 = opts_.max_formula_length_utf16;
  Tokenizer tz(source_, tokenizer_opts);
  const auto& raw = tz.tokens();
  FilterWhitespaceTokens(raw, tokens_);

  // Lift any tokenizer-level errors before parsing so callers see them even
  // if the parse otherwise succeeds. Promotion does not bail the parser.
  // We track which `errors_` entries were promoted from the lexer so a
  // post-parse cleanup pass can drop the ones whose source position falls
  // inside a structured-reference bracket payload (the lexer flags
  // `#All` / `#Headers` / ... as `InvalidErrorLiteral` since they do not
  // match the canonical Excel error catalogue, but those are valid
  // payload bytes once the parser has identified the surrounding
  // `Ident LBracket ... RBracket` shape).
  const std::size_t lexer_errors_first = errors_.size();
  promote_lexer_errors(tz.errors());
  const std::size_t lexer_errors_last = errors_.size();
  // Snapshot the lexeme byte-positions of every lexer error so we can
  // correlate them with `struct_ref_byte_spans_` after parsing. The
  // `errors_` vector itself only stores UTF-16 ranges; the lexeme view
  // gives us byte offsets straight into `source_`.
  std::vector<std::uint32_t> lexer_error_byte_starts;
  lexer_error_byte_starts.reserve(tz.errors().size());
  for (const auto& le : tz.errors()) {
    if (!le.lexeme.empty()) {
      lexer_error_byte_starts.push_back(static_cast<std::uint32_t>(le.lexeme.data() - source_.data()));
    } else {
      // Fallback: errors without a lexeme cannot be range-correlated; flag
      // them as "always preserve" by writing a sentinel that no span will
      // match.
      lexer_error_byte_starts.push_back(detail::kNoBytePos);
    }
  }

  // Optional Excel formula prefix `=`. Only stripped at the very front and
  // only if the very first token is `Eq` (so `=A1=B1` keeps the inner `=`).
  if (!tokens_.empty() && tokens_.front().kind == TokenKind::Eq) {
    pos_ = 1;
  }

  if (peek_kind() == TokenKind::Eof) {
    record_error(ParseErrorCode::UnexpectedEof, peek().range);
    return nullptr;
  }

  root_ = parse_expression(0, SyncContext::TopLevel);
  if (root_ == nullptr) {
    return nullptr;
  }
  if (opts_.top_level_union && peek_kind() == TokenKind::Comma) {
    std::vector<const AstNode*> children;
    children.push_back(root_);
    while (peek_kind() == TokenKind::Comma) {
      advance();  // consume `,`
      AstNode* next_child = parse_expression(0, SyncContext::TopLevel);
      if (next_child == nullptr) {
        return nullptr;
      }
      children.push_back(next_child);
    }
    AstNode* u = make_union_op(arena_, children.data(), static_cast<std::uint32_t>(children.size()));
    if (u == nullptr) {
      return nullptr;
    }
    u->set_range(SpanRange(children.front()->range(), children.back()->range()));
    root_ = u;
  }

  // A run of prefix signs, and a left-associative chain of `%`, a space or a
  // call suffix, is assembled without adding parse_expression frames, one
  // node per operator. Validate the completed tree as well, so those shapes
  // observe the same configured ceiling as nested calls and parentheses
  // before any recursive consumer sees it. A binary or `:` chain is one
  // node. Excel's own limits on calls and grouping parentheses are checked
  // here too, the diagnostic pointing at the first node past one; a formula
  // past any limit is refused whole, as Excel refuses its entry.
  const bool within_depth = ast_depth_within_limit(*root_, opts_.max_parse_depth);
  const AstNode* past_excel = within_depth ? first_node_past_excel_nesting(*root_) : nullptr;
  if (!within_depth || past_excel != nullptr) {
    const TextRange range = root_->range();
    record_error(ParseErrorCode::NestedFormulaTooDeep, past_excel != nullptr ? past_excel->range() : range);
    root_ = make_recovery_placeholder(range);
    if (root_ == nullptr) {
      return nullptr;
    }
  }

  // Trailing tokens that we did not consume are an error; we surface the
  // first such token as UnexpectedToken (recovery here just records and
  // skips so the user sees a single trailing diagnostic, not a cascade).
  // `LBracket` and `Hash` get their own diagnostic because the user almost
  // certainly meant a structured / spilled-range form.
  if (peek_kind() != TokenKind::Eof && !bailed_) {
    const Token& tok = peek();
    if (tok.kind == TokenKind::LBracket) {
      // Reuse parse_atom's balance check by routing through it; the result
      // is an `ErrorPlaceholder` whose payload we discard - we already have
      // a root.
      (void)parse_atom(SyncContext::TopLevel);
    } else if (tok.kind == TokenKind::Hash) {
      record_error_with_token(ParseErrorCode::UnsupportedConstruct, tok.range, tok.lexeme);
      skip_to_sync(SyncContext::TopLevel);
    } else {
      record_error_with_token(ParseErrorCode::UnexpectedToken, tok.range, tok.lexeme);
      skip_to_sync(SyncContext::TopLevel);
    }
  }

  // Drop any lexer-promoted errors whose lexeme byte-offset fell inside a
  // consumed structured-reference bracket payload. The lexer cannot know
  // it is scanning a structured-ref token (it has no parser-level
  // context), so it flags `#All`, `#Headers`, ... as `InvalidErrorLiteral`;
  // by the time we reach this point the parser has identified those bytes
  // as the bracket payload of a `StructuredRef` AST node, so they should
  // not surface as user-visible diagnostics.
  if (!struct_ref_byte_spans_.empty() && lexer_errors_last > lexer_errors_first) {
    auto in_struct_span = [this](std::uint32_t byte_pos) noexcept {
      if (byte_pos == detail::kNoBytePos) {
        return false;
      }
      for (const auto& span : struct_ref_byte_spans_) {
        if (byte_pos >= span.first && byte_pos < span.second) {
          return true;
        }
      }
      return false;
    };
    std::size_t write = lexer_errors_first;
    for (std::size_t read = lexer_errors_first; read < lexer_errors_last; ++read) {
      const std::uint32_t byte_pos = lexer_error_byte_starts[read - lexer_errors_first];
      if (in_struct_span(byte_pos)) {
        continue;
      }
      if (write != read) {
        errors_[write] = errors_[read];
      }
      ++write;
    }
    if (write < lexer_errors_last) {
      const std::size_t removed = lexer_errors_last - write;
      // Shift any post-lexer parse-error entries left to fill the gap.
      for (std::size_t i = lexer_errors_last; i < errors_.size(); ++i) {
        errors_[i - removed] = errors_[i];
      }
      errors_.resize(errors_.size() - removed);
    }
  }
  return root_;
}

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

// ---------------------------------------------------------------------------
// Pratt expression loop
// ---------------------------------------------------------------------------

AstNode* Parser::parse_expression(int min_bp, SyncContext ctx) {
  // Depth guard: the scope exit undoes the increment on every return path.
  ++depth_;
  const DepthScope depth_scope(depth_);
  if (depth_ > opts_.max_parse_depth) {
    record_error(ParseErrorCode::NestedFormulaTooDeep, peek().range);
    skip_to_sync(ctx);
    return make_recovery_placeholder(peek().range);
  }
  if (bailed_) {
    return make_recovery_placeholder(peek().range);
  }

  const std::size_t atom_begin = pos_;
  AstNode* lhs = parse_atom(ctx);
  if (lhs == nullptr) {
    // parse_atom only returns nullptr on arena exhaustion; treat as a hard
    // bail by latching and returning nullptr up the stack.
    bailed_ = true;
    return nullptr;
  }
  // A range the atom folded itself (`A1:.A10`, `A:.A`, `Sheet2!1.:1`).
  if (lhs->kind() == NodeKind::Ref || lhs->kind() == NodeKind::RangeOp) {
    TrimRefMode trim = TrimRefMode::None;
    for (std::size_t i = atom_begin; i < pos_ && i < tokens_.size(); ++i) {
      if (tokens_[i].kind == TokenKind::LParen) {
        trim = TrimRefMode::None;
        break;
      }
      if (tokens_[i].kind == TokenKind::Colon && tokens_[i].trim != TrimRefMode::None) {
        trim = tokens_[i].trim;
      }
    }
    if (trim != TrimRefMode::None) {
      lhs = wrap_trim_ref(lhs, trim);
      if (lhs == nullptr) {
        bailed_ = true;
        return nullptr;
      }
    }
  }

  // The binary or `:` chain `lhs` heads, if any: its further operators share
  // `chain_bp`, and it lives in `chain_` past `mark`.
  const std::uint32_t mark = chain_.mark();
  int chain_bp = 0;

  while (true) {
    const TokenKind kind = peek_kind();
    int chain_right_bp = 0;
    if (chain_.open(mark) &&
        (bailed_ || kind == TokenKind::Whitespace || InfixBindingPower(kind, &chain_right_bp) != chain_bp)) {
      close_chain(lhs, mark);
    }
    if (bailed_) {
      return lhs;
    }

    // Postfix operators first (currently only `%`).
    if (kind == TokenKind::Percent) {
      if (kBpPostfixPercent < min_bp) {
        return lhs;
      }
      const Token& tok = advance();
      AstNode* node = make_unary_op(arena_, UnaryOp::Percent, lhs);
      if (node == nullptr) {
        bailed_ = true;
        return lhs;
      }
      node->set_range(SpanRange(lhs->range(), tok.range));
      lhs = node;
      continue;
    }

    // Postfix `(`: immediately-invoked function expression. Wraps the most
    // recent LHS in a `LambdaCall` node with the parsed argument list.
    // Covers `LAMBDA(x, x+1)(5)`, currying like
    // `LAMBDA(x, LAMBDA(y, x+y))(3)(4)`, and `(some_expr)(args)` where the
    // parenthesised expression evaluates to a Lambda. The normal
    // `Ident(args)` function-call path is unaffected because
    // `parse_ident_or_call_or_full_col` consumes the Ident and the matching
    // `(` together before this loop ever sees them; only an `(` that
    // appears AFTER a fully-parsed subtree falls into this rule.
    if (kind == TokenKind::LParen) {
      // Gate by LHS shape so we do not turn `=TRUE(1)` (Bool literal then
      // `(`) and similar non-callable forms into LambdaCall nodes the user
      // did not write. Only `Lambda` (an immediate IIFE), `LambdaCall`
      // (chained curry), a call returning a function value
      // (`CHOOSE(1,SUM,ABS)(5)`) and a sheet-, self-book- or other-book-qualified name
      // (`Sheet1!Fn(2)`, `[0]!Fn(2)`, `'C:\x\Book.xla'!Fn(2)`, whose unqualified spelling is an
      // ordinary `Call`) participate, plus a cell or area reference
      // (`A1(1)`, `Sheet1!LOG10(100)`, `(A1:A2)(1)`, `(A1,B1)(1)`).
      // Parenthesised lambda expressions like `(LAMBDA(x, x))(5)` still
      // work because `parse_paren_atom` unwraps a single inner expression
      // to its own kind; the outer Lambda kind is preserved across the
      // paren wrapper. The normal `Ident(args)`
      // function-call path is unaffected: `parse_ident_or_call_or_full_col`
      // consumes the Ident and the matching `(` together before this loop
      // ever sees them.
      const NodeKind lk = lhs->kind();
      if (!IsCallableLhs(*lhs)) {
        // Special-case: a *Bool* literal LHS followed by an empty `()` is
        // treated as a no-op so the surrounding Pratt loop can continue and
        // pick up trailing operators. The motivating case is `=TRUE()+0`: the
        // tokenizer always maps `TRUE` / `FALSE` to a Bool literal token, so
        // the Pratt loop sees `Bool '(' ')' '+' '0'`. Without this branch the
        // bail below leaves `()` unconsumed, which then surfaces as
        // `UnexpectedToken` and `skip_to_sync` discards `+0`. Excel's
        // documented behaviour is that `=TRUE()+0` evaluates to `1`.
        //
        // The no-op is deliberately restricted to Bool literals: a Number or
        // Text literal followed by `()` (`=1()`, `="x"()`) is a genuine
        // syntax error and must bail so the diagnostic path reports it rather
        // than silently accepting the LHS. Non-empty arg lists (`=TRUE(1)`)
        // likewise keep the bail path so the "keyword token is always a Bool
        // literal" convention still holds.
        if (lk == NodeKind::Literal && lhs->as_literal().is_boolean() && peek_kind_at(1) == TokenKind::RParen) {
          if (kBpPostfixCall < min_bp) {
            return lhs;
          }
          advance();
          const Token& rparen_tok = advance();
          lhs->set_range(SpanRange(lhs->range(), rparen_tok.range));
          continue;
        }
        return lhs;
      }
      if (kBpPostfixCall < min_bp) {
        return lhs;
      }
      const Token& lparen = advance();
      std::vector<const AstNode*> args;
      if (!parse_call_args(&args, lparen.range, lparen.lexeme)) {
        bailed_ = true;
        return lhs;
      }
      TextRange end_range = lparen.range;
      if (peek_kind() == TokenKind::RParen) {
        const Token& rparen = advance();
        end_range = rparen.range;
      } else if (peek_kind() != TokenKind::Eof) {
        record_error_with_token(ParseErrorCode::ExpectedCloseParen, lparen.range, lparen.lexeme);
      }
      AstNode* node =
          make_lambda_call(arena_, lhs, args.empty() ? nullptr : args.data(), static_cast<std::uint32_t>(args.size()));
      if (node == nullptr) {
        bailed_ = true;
        return lhs;
      }
      node->set_range(SpanRange(lhs->range(), end_range));
      lhs = node;
      continue;
    }

    // Postfix `#`: spilled-range operator (e.g. `=A1#`). The anchor may be
    // written out (`A1#`) or computed by an expression that names a
    // reference: Excel accepts `OFFSET(A1,1,0)#`, `INDIRECT("A2")#`,
    // `CHOOSE(1,A2)#`, `IF(TRUE,A2)#` and a LET-bound `x#`, storing each
    // verbatim, and answers `#REF!` when the anchor turns out to be
    // unusable rather than refusing the formula. What it does refuse at
    // entry is an anchor that cannot name a reference at all -- `"A1"#`
    // and `1#` are rejected before anything is stored -- so a `Literal`
    // or an arithmetic result is a diagnostic here too. The `#` is
    // consumed either way so the surrounding context keeps parsing.
    //
    // Bound tighter than `:` so that `=A1:B2#` first consumes `#` against
    // `B2` (yielding a SpillRef), and the `:` shape check then rejects
    // SpillRef as a range endpoint. `=A1#+B1#` similarly parses as
    // `SpillRef(A1)+SpillRef(B1)`.
    if (kind == TokenKind::Hash) {
      if (kBpPostfixHash < min_bp) {
        return lhs;
      }
      // Always consume `#` so we never re-enter the loop on the same token,
      // even on rejection. The diagnostic carries the Hash token's range.
      const Token& hash_tok = advance();
      // `A:A#` / `1:1#` are not legal Excel spill anchors either.
      if (!is_spill_anchor(*lhs)) {
        record_error_with_token(ParseErrorCode::UnsupportedConstruct, hash_tok.range, hash_tok.lexeme);
        // Surface an `ErrorPlaceholder` so siblings keep parsing.
        AstNode* placeholder = make_recovery_placeholder(SpanRange(lhs->range(), hash_tok.range));
        lhs = placeholder != nullptr ? placeholder : lhs;
        continue;
      }
      const bool computed_anchor = lhs->kind() != NodeKind::Ref;
      AstNode* node = computed_anchor ? make_spill_ref_expr(arena_, lhs) : make_spill_ref(arena_, lhs->as_ref());
      if (node == nullptr) {
        bailed_ = true;
        return lhs;
      }
      node->set_range(SpanRange(lhs->range(), hash_tok.range));
      lhs = node;
      continue;
    }

    int right_bp = 0;
    int bp = InfixBindingPower(kind, &right_bp);
    // Whitespace only carries binding power when the LHS is reference-shaped.
    // The retention pass admits whitespace tokens whose neighbouring token
    // kinds are reference-candidates, but the parser-side AST shape is the
    // authoritative check: e.g. `1 2` slips through retention (Number is
    // Ident-like at the byte level only when treated as literal noise) but
    // must still parse as two separate atoms with the whitespace dropped.
    if (kind == TokenKind::Whitespace) {
      const bool lhs_ref_shaped = lhs->kind() != NodeKind::ErrorPlaceholder && IsRangeOperand(*lhs);
      if (!lhs_ref_shaped) {
        // Treat the retained whitespace as layout: drop it and continue.
        advance();
        bp = 0;
      }
    }
    if (bp == 0 || bp < min_bp) {
      return lhs;
    }

    const Token& op_tok = advance();  // consume the operator token.
    AstNode* rhs = parse_expression(right_bp, ctx);
    if (rhs == nullptr) {
      // Parse_expression always returns a node post-recovery; null means
      // hard failure (arena exhaustion). Surface the existing LHS to the
      // caller so they can salvage a partial tree.
      close_chain(lhs, mark);
      return lhs;
    }

    AstNode* node = nullptr;
    if (kind == TokenKind::Colon) {
      // Validate that `rhs` is something that can plausibly close a range.
      // A literal / unary-op on the rhs of `:` is not an Excel range.
      // `Call` is allowed here because Excel accepts reference-returning
      // calls (`OFFSET(...)`, `INDIRECT(...)`) as `:` endpoints; the
      // evaluator's `resolve_range_endpoint` discriminates between
      // reference-producing calls and value-producing calls (the latter
      // surface as `#VALUE!` at eval time).
      // SpillRef is rejected on both sides: `A1#:B2` and `A1:B2#` are not
      // legal Excel range expressions (the spill operator is terminal).
      // A chain already open validated its left endpoint when it started.
      const bool chain_open = chain_.open(mark);
      const NodeKind lk = chain_open ? NodeKind::RangeOp : lhs->kind();
      const NodeKind rk = rhs->kind();
      if (lk == NodeKind::SpillRef || rk == NodeKind::SpillRef || !(chain_open || IsRangeOperand(*lhs)) ||
          !IsRangeOperand(*rhs)) {
        record_error_with_token(ParseErrorCode::InvalidRange, op_tok.range, op_tok.lexeme);
      }
      if (!chain_open) {
        chain_bp = bp;
        chain_.start_range(*lhs);
      }
      chain_.push_range(*rhs);
      if (op_tok.trim == TrimRefMode::None) {
        continue;
      }
      // A trim operator applies to the whole chain written before it.
      close_chain(lhs, mark);
      if (bailed_) {
        return lhs;
      }
      node = wrap_trim_ref(lhs, op_tok.trim);
    } else if (kind == TokenKind::Whitespace) {
      // Space-as-intersection. The LHS shape was already validated above.
      // A non-reference RHS records `InvalidRange` but we still wrap the
      // children so siblings keep parsing.
      if (!IsRangeOperand(*rhs)) {
        record_error_with_token(ParseErrorCode::InvalidRange, op_tok.range, op_tok.lexeme);
      }
      node = make_intersect_op(arena_, lhs, rhs);
    } else {
      if (!chain_.open(mark)) {
        chain_.start_binary(lhs);
        chain_bp = bp;
      }
      chain_.push_binary(TokenToBinOp(kind), rhs);
      continue;
    }
    if (node == nullptr) {
      bailed_ = true;
      return lhs;
    }
    node->set_range(SpanRange(lhs->range(), rhs->range()));
    lhs = node;
  }
}

void Parser::close_chain(AstNode*& lhs, std::uint32_t mark) {
  if (!chain_.open(mark)) {
    return;
  }
  const TextRange span = SpanRange(chain_.front(mark).range(), chain_.back().range());
  AstNode* node = chain_.close(arena_, mark);
  if (node == nullptr) {
    bailed_ = true;
    return;
  }
  node->set_range(span);
  lhs = node;
}

AstNode* Parser::wrap_trim_ref(AstNode* range, TrimRefMode mode) {
  const AstNode* args[1] = {range};
  AstNode* call = make_call(arena_, trim_ref_function_name(mode), args, 1U);
  if (call != nullptr) {
    call->set_range(range->range());
  }
  return call;
}

// ---------------------------------------------------------------------------
// Atom dispatch
// ---------------------------------------------------------------------------

AstNode* Parser::parse_atom(SyncContext ctx) {
  const TokenKind kind = peek_kind();
  switch (kind) {
    case TokenKind::Number:
      return parse_number_atom();
    case TokenKind::Bool:
      return parse_bool_atom();
    case TokenKind::ErrorLiteral:
      return parse_error_literal_atom();
    case TokenKind::CellRef:
      return parse_cellref_atom();
    case TokenKind::LParen:
      return parse_paren_atom();
    case TokenKind::LBrace:
      return parse_array_literal_atom();
    case TokenKind::At:
      return parse_at_prefix_atom(ctx);
    case TokenKind::Plus:
    case TokenKind::Minus:
      return parse_unary_prefix_atom(ctx);
    case TokenKind::Ident:
      return parse_ident_or_call_or_full_col();
    case TokenKind::SheetName:
      return parse_quoted_qualifier_ref(ctx);
    case TokenKind::ExternalQualifier: {
      // `[book]sheet`, `[book]sheet:sheet_end` or the book-scope `[book]`;
      // the tokenizer only emits the token when the run shapes are well formed.
      const Token& qualifier = advance();
      const std::string_view lex = qualifier.lexeme;
      const std::size_t close = lex.find(']');
      const std::string_view book = lex.substr(1, close - 1);
      std::string_view sheet = lex.substr(close + 1);
      std::string_view sheet_end;
      if (const std::size_t colon = sheet.find(':'); colon != std::string_view::npos) {
        sheet_end = sheet.substr(colon + 1);
        sheet = sheet.substr(0, colon);
      }
      AstNode* ext = parse_external_ref_tail({}, book, sheet, sheet_end, qualifier.range);
      if (ext != nullptr) {
        return ext;
      }
      skip_to_sync(ctx);
      return make_recovery_placeholder(qualifier.range);
    }
    case TokenKind::LBracket: {
      // `[` opening an atom that is no bare `[book]sheet!` qualifier: the
      // self-book name `[0]!Name`, which is how Excel stores `Book!Name`; or
      // a *bare* structured reference (`=[@col]`, `=[col]`), which binds to
      // `bare_structured_ref_table` and without one stays
      // `UnsupportedConstruct`, as does a qualifier whose book or sheet needs
      // quoting (`=[My Book.xlsx]Sheet!A1`) and a link index other than `[0]`
      // before a name (`[1]!Name`); `[Src2]!Name` is an `ExternalQualifier`.
      //
      // Table-qualified structured refs (`=Table[col]`, `=Table[@col]`)
      // never reach this arm: they dispatch through `TokenKind::Ident`
      // to `parse_ident_or_call_or_full_col`, which builds a real
      // `StructuredRef` node.
      if (detail::IsBookIndexQualifier(peek_kind(), peek_kind_at(1), peek_kind_at(2), peek_kind_at(3)) &&
          peek_at(1).lexeme == detail::kSelfBookIndex) {
        const Token& open = advance();  // LBracket
        const Token& index = advance();
        advance();  // RBracket
        AstNode* ext = parse_external_ref_tail({}, index.lexeme, {}, {}, open.range);
        if (ext != nullptr) {
          return ext;
        }
        skip_to_sync(ctx);
        return make_recovery_placeholder(open.range);
      }
      const Token& lbracket = peek();
      const std::size_t close_offset = matching_rbracket_offset(0);
      const bool found_close = close_offset != 0;
      if (found_close && !opts_.bare_structured_ref_table.empty()) {
        // Inside a table, `[...]` names that table.
        return consume_structured_ref(opts_.bare_structured_ref_table, lbracket.range, 0, close_offset);
      }
      const ParseErrorCode code =
          found_close ? ParseErrorCode::UnsupportedConstruct : ParseErrorCode::UnbalancedBrackets;
      return recover_with_placeholder(code, lbracket, ctx);
    }
    case TokenKind::String:
      return parse_string_atom();
    case TokenKind::Hash: {
      // A `#` with no anchor before it. Surface a single, unmistakable
      // diagnostic and recover.
      const Token& tok = peek();
      return recover_with_placeholder(ParseErrorCode::UnsupportedConstruct, tok, ctx);
    }
    case TokenKind::Invalid: {
      // The tokenizer already recorded a LexerError for this; promote to a
      // parser-level UnexpectedToken so the caller sees one definite stop.
      const Token& tok = peek();
      record_error_with_token(ParseErrorCode::UnexpectedToken, tok.range, tok.lexeme);
      advance();
      skip_to_sync(ctx);
      return make_recovery_placeholder(tok.range);
    }
    case TokenKind::Eof: {
      record_error(ParseErrorCode::UnexpectedEof, peek().range);
      return make_recovery_placeholder(peek().range);
    }
    default: {
      const Token& tok = peek();
      return recover_with_placeholder(ParseErrorCode::ExpectedExpression, tok, ctx);
    }
  }
}

}  // namespace parser
}  // namespace formulon
