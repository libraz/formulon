
#include <cstdint>
#include <string_view>
#include <vector>

#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/parse_error.h"
#include "parser/parser.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "utils/expected.h"  // FM_CHECK
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace parser {

using detail::HasWorkbookExtension;
using detail::kBpAtPrefix;
using detail::kBpUnaryPrefix;
using detail::make_literal_at;
using detail::SpanRange;

namespace detail {

AstNode* make_literal_at(Arena& arena, Value v, TextRange range) {
  AstNode* n = make_literal(arena, v);
  if (n != nullptr) {
    n->set_range(range);
  }
  return n;
}

}  // namespace detail

namespace {

// Returns true iff `lexeme` names the special form `form`, ignoring an
// optional case-insensitive `_xlfn.` storage prefix. Excel's name manager
// stores a reusable LAMBDA / LET as `_xlfn.LAMBDA(...)` / `_xlfn.LET(...)`
// so that older Excel versions do not misinterpret it; `parser::strip_storage_prefixes`
// canonicalises `formula_text` at every known ingestion point, but the
// parser also recognises the prefixed spelling directly so a caller that
// hands it un-normalised text still gets LET / LAMBDA's dedicated
// binding-name grammar instead of being parsed (incorrectly) as an
// ordinary function call.
bool is_special_form(std::string_view lexeme, std::string_view form) noexcept {
  if (lexeme.size() > kFnPrefix.size() && strings::case_insensitive_starts_with(lexeme, kFnPrefix)) {
    lexeme.remove_prefix(kFnPrefix.size());
  }
  return strings::case_insensitive_eq(lexeme, form);
}

}  // namespace

AstNode* Parser::parse_number_atom() {
  const Token& tok = peek();
  // Full-row promotion: `Number Colon Number` -> ref like `1:1` / `$1:$1`.
  if (peek_kind_at(1) == TokenKind::Colon && peek_kind_at(2) == TokenKind::Number) {
    return parse_full_row_or_number(tok);
  }
  // A `$`-anchored row index (`$1`) is emitted by the tokenizer as a Number
  // whose lexeme retains the `$`. It is only meaningful as a whole-row
  // reference endpoint (`$1:$1`), handled above; standalone it is neither a
  // valid literal nor a valid reference, so surface a diagnostic rather than
  // silently decoding it as the bare number after the `$` (which would make
  // `=$1` evaluate to 1).
  if (!tok.lexeme.empty() && tok.lexeme.front() == '$') {
    record_error_with_token(ParseErrorCode::InvalidReference, tok.range, tok.lexeme);
    advance();
    return make_recovery_placeholder(tok.range);
  }
  advance();
  return make_literal_at(arena_, Value::number(tok.number), tok.range);
}

AstNode* Parser::parse_full_row_or_number(const Token& first) {
  // first is the leading Number, currently at pos_. Both ends must be
  // (optionally `$`-anchored) pure digit lexemes naming a valid row.
  const Token& second = peek_at(2);
  Reference lhs_ref;
  Reference rhs_ref;
  if (!decode_full_row_endpoint(first, &lhs_ref) || !decode_full_row_endpoint(second, &rhs_ref)) {
    // A `$`-anchored endpoint that failed the whole-row decode (e.g.
    // `$1:$99999999`) is not a valid literal either; surface a diagnostic
    // rather than silently decoding `$1` as the bare number 1.
    if (!first.lexeme.empty() && first.lexeme.front() == '$') {
      record_error_with_token(ParseErrorCode::InvalidReference, first.range, first.lexeme);
      advance();
      return make_recovery_placeholder(first.range);
    }
    // Not a valid full-row form; fall back to a plain number literal and let
    // the binary `:` rule glue it to whatever follows.
    advance();
    return make_literal_at(arena_, Value::number(first.number), first.range);
  }
  // Consume Number, Colon, Number: `1:1` is a single whole-row Ref, `1:3`
  // a range spanning two.
  advance();
  advance();
  advance();
  return make_whole_axis_ref(lhs_ref, rhs_ref, first.range, second.range);
}

AstNode* Parser::parse_bool_atom() {
  const Token& tok = advance();
  return make_literal_at(arena_, Value::boolean(tok.boolean), tok.range);
}

AstNode* Parser::parse_string_atom() {
  // The token's `text` field is the escape-resolved payload, already interned
  // in the tokenizer arena, so we can hand it straight to `Value::text`
  // without copying.
  const Token& tok = advance();
  return make_literal_at(arena_, Value::text(tok.text), tok.range);
}

TextRange Parser::consume_ref_error_glued_tail(TextRange base_range, GluedRefErrorTail* tail) {
  *tail = GluedRefErrorTail{};
  const TokenKind k = peek_kind();
  if (k == TokenKind::ErrorLiteral && peek().error_code == ErrorCode::Ref) {
    const Token& second = advance();
    tail->present = true;
    return SpanRange(base_range, second.range);
  }
  if (k == TokenKind::CellRef) {
    const Token& first = advance();
    TextRange range = SpanRange(base_range, first.range);
    bool decoded = decode_cellref_lexeme(first.lexeme, &tail->first);
    if (peek_kind() == TokenKind::Colon && peek_kind_at(1) == TokenKind::CellRef) {
      advance();  // Colon
      const Token& second = advance();
      range = SpanRange(range, second.range);
      decoded = decoded && decode_cellref_lexeme(second.lexeme, &tail->last);
      tail->is_range = true;
    }
    tail->present = decoded;
    tail->has_address = decoded;
    return range;
  }
  // A whole column or row pair (`A:A`, `$A:$B`, `1:3`); a lone `A` or `1` is
  // left for the caller to reject.
  if (!decode_whole_axis_pair(0, &tail->first, &tail->last)) {
    *tail = GluedRefErrorTail{};
    return base_range;
  }
  advance();
  advance();
  const Token& end = advance();
  tail->present = true;
  tail->has_address = true;
  tail->is_range = !whole_axis_pair_is_single(tail->first, tail->last);
  return SpanRange(base_range, end.range);
}

AstNode* Parser::parse_error_literal_atom() {
  const Token& tok = advance();
  TextRange range = tok.range;
  GluedRefErrorTail tail;
  if (tok.error_code == ErrorCode::Ref) {
    range = consume_ref_error_glued_tail(range, &tail);
  }
  AstNode* n = !tail.present ? make_error_literal(arena_, tok.error_code)
                             : make_dead_sheet_ref_error(arena_, tail.has_address ? &tail.first : nullptr,
                                                         tail.has_address && tail.is_range ? &tail.last : nullptr);
  if (n == nullptr) {
    return nullptr;
  }
  n->set_range(range);
  return n;
}

AstNode* Parser::parse_paren_atom() {
  const Token& lparen = advance();
  AstNode* inner = parse_expression(0, SyncContext::Paren);
  if (inner == nullptr) {
    // Hard arena failure during recovery; propagate.
    return nullptr;
  }
  // Top-level parenthesised comma list = reference union. Excel's
  // `=AREAS((A1,B2))` and `=SUM((A1:B2,C3:D4))` rely on this. The comma
  // here cannot be confused with a function-arg separator because that is
  // consumed inside the call parser; reaching `parse_paren_atom` means we
  // are in a grouped-expression context.
  if (peek_kind() == TokenKind::Comma) {
    std::vector<const AstNode*> children;
    children.push_back(inner);
    while (peek_kind() == TokenKind::Comma) {
      advance();  // consume `,`
      AstNode* next_child = parse_expression(0, SyncContext::Paren);
      if (next_child == nullptr) {
        return nullptr;
      }
      children.push_back(next_child);
    }
    if (peek_kind() != TokenKind::RParen) {
      record_error_with_token(ParseErrorCode::ExpectedCloseParen, lparen.range, lparen.lexeme);
      // Best-effort recovery: emit the union we have so far. Children are
      // already valid subtrees (possibly placeholders); make_union_op can
      // build a node from any vector with size >= 2.
      AstNode* u = make_union_op(arena_, children.data(), static_cast<std::uint32_t>(children.size()));
      if (u != nullptr) {
        u->set_range(lparen.range);
      }
      return u;
    }
    const Token& rparen = advance();
    AstNode* u = make_union_op(arena_, children.data(), static_cast<std::uint32_t>(children.size()));
    if (u == nullptr) {
      return nullptr;
    }
    u->set_range(SpanRange(lparen.range, rparen.range));
    u->add_paren();
    return u;
  }
  if (peek_kind() != TokenKind::RParen) {
    record_error_with_token(ParseErrorCode::ExpectedCloseParen, lparen.range, lparen.lexeme);
    // `inner` is still a usable subtree (possibly a placeholder). Return it
    // so the surrounding context can keep going; do not consume EOF.
    return inner;
  }
  const Token& rparen = advance();
  inner->set_range(SpanRange(lparen.range, rparen.range));
  inner->add_paren();
  return inner;
}

AstNode* Parser::parse_array_literal_atom() {
  const Token& lbrace = advance();
  std::vector<const AstNode*> elements;  // row-major.
  std::uint32_t cols = 0;
  std::uint32_t cur_row_cols = 0;
  std::uint32_t rows = 1;

  // Consume one element. Excel inline arrays only allow scalar literals
  // (number / bool / error). We deliberately do NOT recurse into the full
  // expression grammar.
  auto parse_element = [&]() -> AstNode* {
    const TokenKind k = peek_kind();
    AstNode* node = nullptr;
    // Allow a unary minus / plus in front of a number literal (Excel does).
    UnaryOp prefix_op = UnaryOp::Plus;
    bool have_prefix = false;
    if (k == TokenKind::Minus) {
      have_prefix = true;
      prefix_op = UnaryOp::Minus;
      advance();
    } else if (k == TokenKind::Plus) {
      have_prefix = true;
      advance();
    }
    const TokenKind k2 = peek_kind();
    switch (k2) {
      case TokenKind::Number: {
        const Token& nt = advance();
        const double signed_val = prefix_op == UnaryOp::Minus ? -nt.number : nt.number;
        return make_literal_at(arena_, Value::number(signed_val), nt.range);
      }
      case TokenKind::Bool: {
        const Token& bt = advance();
        return make_literal_at(arena_, Value::boolean(bt.boolean), bt.range);
      }
      case TokenKind::ErrorLiteral: {
        const Token& et = advance();
        node = make_error_literal(arena_, et.error_code);
        if (node != nullptr) {
          node->set_range(et.range);
        }
        return node;
      }
      case TokenKind::String: {
        if (have_prefix) {
          // Unary -/+ is only meaningful on numeric literals inside an
          // array; a prefix on a string surfaces as a syntax error. Mirror
          // the recovery in the `default:` arm so siblings keep parsing.
          const Token& tok = peek();
          record_error_with_token(ParseErrorCode::ExpectedExpression, tok.range, tok.lexeme);
          skip_to_sync(SyncContext::ArrayElem);
          return make_recovery_placeholder(tok.range);
        }
        // The tokenizer's `text` field is the escape-resolved payload,
        // already interned in the tokenizer arena, so we can hand it
        // straight to `Value::text` without copying — same pattern as
        // `parse_string_atom` for the top-level grammar.
        const Token& st = advance();
        return make_literal_at(arena_, Value::text(st.text), st.range);
      }
      default: {
        const Token& tok = peek();
        return recover_with_placeholder(ParseErrorCode::ExpectedExpression, tok, SyncContext::ArrayElem);
      }
    }
  };

  auto append_element = [&]() -> bool {
    AstNode* el = parse_element();
    if (el == nullptr) {
      return false;
    }
    elements.push_back(el);
    ++cur_row_cols;
    return true;
  };

  if (!append_element()) {
    return nullptr;
  }

  while (true) {
    if (bailed_) {
      break;
    }
    const TokenKind k = peek_kind();
    if (k == TokenKind::RBrace) {
      break;
    }
    if (k == TokenKind::Comma) {
      advance();
      if (!append_element()) {
        return nullptr;
      }
      continue;
    }
    if (k == TokenKind::Semicolon) {
      // End of a row. Establish or check the column count.
      if (cols == 0) {
        cols = cur_row_cols;
      } else if (cur_row_cols != cols) {
        // A jagged array cannot be reified as a 2D AstNode. Record the
        // diagnostic, skip to the closing `}` (consuming it), and return
        // a placeholder so siblings continue to parse.
        record_error(ParseErrorCode::ArrayRowMismatch, peek().range);
        while (peek_kind() != TokenKind::RBrace && peek_kind() != TokenKind::Eof) {
          advance();
        }
        if (peek_kind() == TokenKind::RBrace) {
          advance();
        }
        return make_recovery_placeholder(lbrace.range);
      }
      cur_row_cols = 0;
      ++rows;
      advance();
      if (!append_element()) {
        return nullptr;
      }
      continue;
    }
    if (k == TokenKind::Eof) {
      record_error_with_token(ParseErrorCode::UnbalancedBraces, lbrace.range, lbrace.lexeme);
      // Synthesise a placeholder to carry the brace's source range.
      return make_recovery_placeholder(lbrace.range);
    }
    record_error_with_token(ParseErrorCode::ExpectedCommaOrSemiInArray, peek().range, peek().lexeme);
    skip_to_sync(SyncContext::ArrayElem);
  }

  // Final row's column count must match (or initialise) the array width.
  if (cols == 0) {
    cols = cur_row_cols;
  } else if (cur_row_cols != cols) {
    record_error(ParseErrorCode::ArrayRowMismatch, peek().range);
    if (peek_kind() == TokenKind::RBrace) {
      advance();
    }
    return make_recovery_placeholder(lbrace.range);
  }

  if (peek_kind() != TokenKind::RBrace) {
    record_error_with_token(ParseErrorCode::UnbalancedBraces, lbrace.range, lbrace.lexeme);
    return make_recovery_placeholder(lbrace.range);
  }
  const Token& rbrace = advance();

  FM_CHECK(elements.size() == static_cast<std::size_t>(rows) * cols, "array element count mismatch after parse");
  AstNode* n = make_array_literal(arena_, rows, cols, elements.data());
  if (n == nullptr) {
    return nullptr;
  }
  n->set_range(SpanRange(lbrace.range, rbrace.range));
  return n;
}

AstNode* Parser::parse_at_prefix_atom(SyncContext ctx) {
  const Token& at_tok = advance();
  // `@` binds at `kBpAtPrefix`: tighter than every arithmetic / comparison
  // operator but looser than the reference operators (`:`, space intersect,
  // postfix `#`), so it absorbs a reference operand (`@A1:B2`) without also
  // swallowing a following `*2` (see `parser_detail.h` for the full
  // rationale and the binding-power table in `parser.cpp`).
  AstNode* operand = parse_expression(kBpAtPrefix, ctx);
  if (operand == nullptr) {
    return nullptr;
  }
  AstNode* n = make_implicit_intersection(arena_, operand);
  if (n == nullptr) {
    return nullptr;
  }
  n->set_range(SpanRange(at_tok.range, operand->range()));
  return n;
}

AstNode* Parser::parse_unary_prefix_atom(SyncContext ctx) {
  // A run of signs (`---1`) is read in this one frame and wrapped innermost
  // first, so its length costs no recursion; Excel takes 1024 of them.
  const std::size_t first_sign = pos_;
  while (peek_kind() == TokenKind::Plus || peek_kind() == TokenKind::Minus) {
    advance();
  }
  const std::size_t end_sign = pos_;
  AstNode* operand = parse_expression(kBpUnaryPrefix, ctx);
  for (std::size_t i = end_sign; operand != nullptr && i > first_sign; --i) {
    const Token& sign_tok = tokens_[i - 1U];
    AstNode* n = make_unary_op(arena_, sign_tok.kind == TokenKind::Minus ? UnaryOp::Minus : UnaryOp::Plus, operand);
    if (n != nullptr) {
      n->set_range(SpanRange(sign_tok.range, operand->range()));
    }
    operand = n;
  }
  return operand;
}

AstNode* Parser::parse_cellref_atom() {
  const Token& tok = advance();
  Reference r;
  if (!decode_cellref_lexeme(tok.lexeme, &r)) {
    record_error_with_token(ParseErrorCode::InvalidReference, tok.range, tok.lexeme);
    return make_recovery_placeholder(tok.range);
  }
  AstNode* n = make_ref(arena_, r);
  if (n == nullptr) {
    return nullptr;
  }
  n->set_range(tok.range);
  return n;
}

bool Parser::parse_call_args(std::vector<const AstNode*>* args, TextRange open_range, std::string_view open_lexeme) {
  if (peek_kind() == TokenKind::RParen) {
    return true;
  }
  while (true) {
    if (bailed_) {
      break;
    }
    // Empty argument slot: Excel allows `FN(a,,b)` and treats the missing
    // slot as blank / the function's documented default. Inject a Blank
    // literal rather than invoking parse_expression (which has no grammar
    // production for an empty arg).
    AstNode* arg = nullptr;
    const TokenKind here = peek_kind();
    if (here == TokenKind::Comma || here == TokenKind::RParen) {
      arg = make_literal_at(arena_, Value::blank(), peek().range);
    } else {
      arg = parse_expression(0, SyncContext::CallArg);
    }
    if (arg == nullptr) {
      return false;
    }
    args->push_back(arg);
    if (peek_kind() == TokenKind::Comma) {
      advance();
      continue;
    }
    if (peek_kind() == TokenKind::RParen) {
      break;
    }
    if (peek_kind() == TokenKind::Eof) {
      record_error_with_token(ParseErrorCode::ExpectedCloseParen, open_range, open_lexeme);
      break;
    }
    // Unexpected token between args - record and try to recover.
    record_error_with_token(ParseErrorCode::ExpectedComma, peek().range, peek().lexeme);
    skip_to_sync(SyncContext::CallArg);
    if (peek_kind() == TokenKind::Comma) {
      advance();
      continue;
    }
    if (peek_kind() == TokenKind::RParen || peek_kind() == TokenKind::Eof) {
      break;
    }
  }
  return true;
}

std::string_view Parser::consume_bracket_payload(std::size_t lbracket_offset, std::size_t close_offset,
                                                 TextRange* close_range) {
  const Token& lbracket = peek_at(lbracket_offset);
  const Token& rbracket = peek_at(close_offset);
  // The lexemes are views into `source_`, so pointer arithmetic gives the
  // payload's byte span (after `[`, before `]`), whitespace runs the tokenizer
  // dropped included.
  const auto payload_start = static_cast<std::size_t>(lbracket.lexeme.data() + lbracket.lexeme.size() - source_.data());
  const auto payload_end = static_cast<std::size_t>(rbracket.lexeme.data() - source_.data());
  // Lexer diagnostics inside the payload (`#All`, `#Headers`, ...) are
  // dropped via this span.
  struct_ref_byte_spans_.emplace_back(static_cast<std::uint32_t>(payload_start),
                                      static_cast<std::uint32_t>(payload_end));
  *close_range = rbracket.range;
  for (std::size_t i = 0; i <= close_offset; ++i) {
    advance();
  }
  return source_.substr(payload_start, payload_end - payload_start);
}

AstNode* Parser::consume_structured_ref(std::string_view table_name, const TextRange& start_range,
                                        std::size_t lbracket_offset, std::size_t close_offset) {
  TextRange close_range;
  // The payload goes into the node verbatim; the resolver re-parses its
  // specifiers, column ranges and `@` shorthand at evaluation time.
  const std::string_view payload = consume_bracket_payload(lbracket_offset, close_offset, &close_range);
  const TextRange span = SpanRange(start_range, close_range);
  AstNode* n = make_structured_ref(arena_, table_name, payload, StructuredRefModifier::None);
  if (n != nullptr) {
    n->set_range(span);
  }
  return n;
}

AstNode* Parser::parse_ident_or_call_or_full_col(SyncContext ctx) {
  // Ident followed by:
  //   `(`   -> function call (preserving Ident lexeme as the function name).
  //   `!`   -> unquoted sheet qualifier (the Ident is the sheet name).
  //   `[`   -> structured (table) reference (`Table[Col]`, `Table[#All]`,
  //            `Table[[#Headers],[Col]]`, etc.). The ident lexeme is the
  //            table name; the bracket payload is captured verbatim and the
  //            resolver re-parses it at evaluation time.
  //   `:`   -> potential full-column reference, iff both sides are valid
  //            column-letter runs of equal absolute index.
  //   else  -> NameRef.
  const Token& ident = peek();
  const TokenKind next = peek_kind_at(1);

  if (next == TokenKind::LBracket) {
    // Scan forward through balanced brackets to locate the matching `]`. We
    // record the byte offsets of the outer `[` and `]` lexemes so we can
    // slice the raw bracket payload (including any whitespace runs the
    // tokenizer dropped) from the source buffer.
    const Token& lbracket = peek_at(1);
    const std::size_t close_offset = matching_rbracket_offset(1);
    if (close_offset == 0) {
      // Step past the ident and the open `[` so the resync starts at bracket depth 0.
      record_error_with_token(ParseErrorCode::UnbalancedBrackets, lbracket.range, lbracket.lexeme);
      const TextRange range = lbracket.range;
      advance();  // Ident
      advance();  // `[`
      skip_to_sync(ctx);
      return make_recovery_placeholder(range);
    }
    return consume_structured_ref(ident.lexeme, ident.range, 1, close_offset);
  }

  if (next == TokenKind::LParen) {
    // LET is a special form: binding names are bare identifiers that must
    // NOT be resolved as cell references. Detect it before the generic
    // argument loop kicks in so name slots go through a dedicated parse path.
    if (is_special_form(ident.lexeme, "LET")) {
      return parse_let_call(ident);
    }
    // LAMBDA is a special form: each non-final slot is a bare parameter name
    // (NOT a name=value pair), and the final slot is the body. Detect it
    // here so the parameter slots go through a dedicated parse path.
    if (is_special_form(ident.lexeme, "LAMBDA")) {
      return parse_lambda_call(ident);
    }
    const std::string_view fn_name = ident.lexeme;
    const TextRange call_start = ident.range;
    advance();  // Ident
    advance();  // LParen
    std::vector<const AstNode*> args;
    if (!parse_call_args(&args, call_start, fn_name)) {
      return nullptr;
    }
    const bool closed = peek_kind() == TokenKind::RParen;
    // Recovery already handled the diagnostic for the EOF case; only emit
    // here if we somehow stopped on a non-RParen non-EOF token.
    if (!closed && peek_kind() != TokenKind::Eof) {
      record_error_with_token(ParseErrorCode::ExpectedCloseParen, call_start, fn_name);
    }
    const TextRange range = closed ? SpanRange(call_start, advance().range) : call_start;
    AstNode* n =
        make_call(arena_, fn_name, args.empty() ? nullptr : args.data(), static_cast<std::uint32_t>(args.size()));
    if (n != nullptr) {
      n->set_range(range);
    }
    return n;
  }

  if (next == TokenKind::Bang) {
    const std::string_view sheet = ident.lexeme;
    const TextRange sheet_range = ident.range;
    advance();  // Ident
    // `Book.xlsx!Name`: a qualifier spelled as a workbook file names that
    // workbook's book-scope name; with cells after the `!` it stays a sheet.
    if (HasWorkbookExtension(sheet) && defined_name_at(1)) {
      AstNode* ext = parse_external_ref_tail({}, sheet, {}, {}, sheet_range);
      if (ext != nullptr) {
        return ext;
      }
      skip_to_sync(ctx);
      return make_recovery_placeholder(sheet_range);
    }
    AstNode* n = parse_sheet_qualified_ref(sheet, /*quoted=*/false, sheet_range);
    if (n != nullptr) {
      return n;
    }
    skip_to_sync(ctx);
    return make_recovery_placeholder(sheet_range);
  }

  // 3-D reference `Sheet2:Sheet3!A1`: an Ident followed by `:` then a bare
  // sheet name and then `!` (a quoted second sheet leaves `:` the range
  // operator). This must be checked before the whole-column `A:A` rule below
  // so a sheet name that happens to also be column-shaped is not mis-parsed.
  // Before a defined name (`S1:S2!nm`) or after a LET / LAMBDA name bound in scope (`x:Sheet1!A1`, `LET(LE,5,LE:B)`)
  // the `:` is the range operator instead; a bound right side does not stop the column pair, and a trim colon does
  // not count as bound.
  const bool name_follows_span = qualified_name_at(2);
  const bool bound_left =
      peek_at(1).trim == TrimRefMode::None && detail::ContainsNameIgnoreCase(binding_scope_, ident.lexeme);
  if (next == TokenKind::Colon && sheet_span_end_at(2) && peek_kind_at(3) == TokenKind::Bang && !name_follows_span &&
      !bound_left) {
    const std::string_view sheet1 = ident.lexeme;
    const TextRange sheet1_range = ident.range;
    advance();  // Ident (sheet1)
    AstNode* n = parse_3d_ref(sheet1, sheet1_range);
    if (n != nullptr) {
      return n;
    }
    skip_to_sync(ctx);
    return make_recovery_placeholder(sheet1_range);
  }

  Reference lhs_ref;
  Reference rhs_ref;
  if (!name_follows_span && !bound_left && decode_whole_axis_pair(0, &lhs_ref, &rhs_ref)) {
    // `A:A` is a single whole-column Ref, `A:C` a range spanning two.
    const Token& rhs = peek_at(2);
    advance();  // Ident
    advance();  // Colon
    advance();  // Ident
    return make_whole_axis_ref(lhs_ref, rhs_ref, ident.range, rhs.range);
  }
  // Otherwise the Ident is a defined name; the binary `:` rule will pair it
  // with whatever the RHS atom parses to.

  // Default: NameRef.
  advance();
  AstNode* n = make_name_ref(arena_, ident.lexeme);
  if (n == nullptr) {
    return nullptr;
  }
  n->set_range(ident.range);
  return n;
}

}  // namespace parser
}  // namespace formulon
