//
// Pratt parser core.
//
// Consumes the token stream emitted by `Tokenizer` and produces an
// `AstNode` tree built with the parser's factory functions. Scope:
//
//   * Atoms: numeric / boolean / error literals, cell refs, sheet-qualified
//     refs, full-column / full-row refs, defined-name refs, parenthesised
//     expressions, inline array literals (`{1,2;3,4}`), a top-level
//     parenthesised comma list as a reference union (`=SUM((A1:B2,C3:D4))`).
//   * Function calls (`IDENT(args, ...)`), including immediately-invoked and
//     curried `LAMBDA` calls (`LAMBDA(x, x+1)(5)`).
//   * Operators (high -> low precedence): postfix `(` (IIFE / curry), postfix
//     `#` (spill), `:` range, space-as-intersection, prefix `+`/`-`, prefix
//     `@` (implicit-intersection), postfix `%`, `^`, `*` `/`, binary `+` `-`,
//     `&`, comparisons (`=`, `<>`, `<`, `<=`, `>`, `>=`). Every binary
//     operator left-associates, including repeated `^` (`2^3^2` = 64,
//     matching Excel 365).
//
//   * External-workbook references as the formula bar spells them:
//     `[Book.xlsx]Sheet!A1` (cell, range, whole column or row, or a
//     sheet-local name), the 3-D `[Book.xlsx]S1:S2!A1`, the quoted and
//     path-qualified `'/dir/[Book.xlsx]My Sheet'!A1`, and book-scope names
//     `Book.xlsx!Name` / `'/dir/Book.xlsx'!Name`. The book is kept as
//     spelled; binding it to an external link is the workbook's job.
//
// Out of scope for the current parser:
//   * Suggestion engine (the `ParseError::suggestion` slot is reserved but
//     never populated yet).
//
// Recovery: panic-mode. On any error inside an expression the parser
// records a diagnostic, skips tokens up to the next
// matching synchronisation point (closing paren, comma, semicolon, etc.),
// and substitutes an `ErrorPlaceholder` node for the unparseable subtree.
// Subsequent siblings (next call argument, next array element, next infix
// term) are still parsed, so a single formula can yield multiple errors.

#ifndef FORMULON_PARSER_PARSER_H_
#define FORMULON_PARSER_PARSER_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "parser/ast.h"
#include "parser/lexer_error.h"
#include "parser/parse_error.h"
#include "parser/parse_status.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {

/// Tunable parser limits.
///
/// `max_error_count` caps the size of the error list before the parser
/// short-circuits with a final `TooManyErrors` sentinel and stops doing
/// useful work. `max_parse_depth` bounds how deeply nested an expression
/// may recurse before we emit `NestedFormulaTooDeep` and bail to the
/// nearest sync point; this is the parser's stack-overflow guard. Excel's
/// own entry limits (`kMaxFunctionNesting`, `kMaxGroupingParenDepth`) are
/// fixed and checked on the finished tree, which a formula past them leaves
/// as one `ErrorPlaceholder` with a `NestedFormulaTooDeep` diagnostic.
struct ParserOptions {
  /// Total cap on the size of the diagnostic list, including the
  /// `TooManyErrors` sentinel that the parser appends when the cap is
  /// reached. With the default of `50` the parser emits up to **49**
  /// real diagnostics plus **1** trailing `TooManyErrors` sentinel —
  /// `errors_.size() <= max_error_count` is preserved as an invariant by
  /// the cap check in `parser.cpp`. After the sentinel is appended,
  /// further parsing is skipped (the parser short-circuits).
  std::uint32_t max_error_count = 50;
  /// Maximum nesting depth, in AST nodes along any path: parentheses, calls,
  /// unary and postfix operator runs, and a binary operator inside another's
  /// operand. A run of prefix signs is parsed without recursion but still
  /// counts here, one node per sign. A flat run of binary operators
  /// sharing one binding power (`=A1+A2+...+An`) is a single node, so its
  /// length is bounded by the formula-length limit (`TokenizerOptions::
  /// max_formula_length_utf16`) rather than by this cap. Every recursive
  /// consumer of the tree (`ast_format`, `ast_shift`, the XLSB `ptg_reader`
  /// decode-time check, the evaluator) walks it under the same bound.
  ///
  /// Two different stacks have to hold. On native builds it is the thread
  /// stack: megabytes on the main thread, but a worker started with default
  /// attributes gets 512 KiB on macOS. On WASM it is the shadow stack, whose
  /// size is a link-time constant: `cmake/FormulonWasm.cmake` pins
  /// `STACK_SIZE` from what the deepest tree this cap admits costs, as
  /// `tests/wasm/stack_probe.cpp` measures it, rather than inheriting
  /// Emscripten's 64 KiB default. Raising the cap means recomputing and
  /// re-pinning that flag, not just editing this number -- an overflow there
  /// is untrappable, and the engine is built with exceptions off, so there is
  /// nothing to catch it with either way.
  std::uint32_t max_parse_depth = kMaxFormulaAstDepth;
  /// Input length cap handed to the tokenizer. Callers that parse a text
  /// rewritten from an already length-checked formula raise it to the
  /// rewritten length.
  std::uint32_t max_formula_length_utf16 = TokenizerOptions{}.max_formula_length_utf16;
  /// Table an unqualified structured reference (`[@Qty]`, `[Qty]`) binds
  /// to, as for a formula entered inside that table. Empty rejects one as
  /// `UnsupportedConstruct`. Must outlive the parse result.
  std::string_view bare_structured_ref_table;
  /// Reads a top-level comma as the reference union operator, as in a
  /// defined-name body (`Sheet1!$A$1,Sheet1!$B$1`). The union is built as
  /// the parenthesised form is, without a recorded parenthesis. Off for
  /// cell formulas, where a top-level comma stays an error.
  bool top_level_union = false;
};

/// The options a defined-name body parses under.
inline ParserOptions name_body_options() {
  ParserOptions opts;
  opts.top_level_union = true;
  return opts;
}

/// Single-shot Pratt parser.
///
/// `source` and `arena` must outlive the parser and any `AstNode` it returns.
/// The parser drives a fresh `Tokenizer` internally; callers do not need to
/// pre-tokenise.
class Parser {
 public:
  /// Builds a parser over `source`. The AST is allocated in `arena`.
  Parser(std::string_view source, Arena& arena, ParserOptions opts = {}) noexcept;

  Parser(const Parser&) = delete;
  Parser& operator=(const Parser&) = delete;
  Parser(Parser&&) = delete;
  Parser& operator=(Parser&&) = delete;

  /// Parses the source. Returns the root expression node.
  ///
  /// With panic-mode recovery enabled the root may be non-null even when
  /// `errors()` is non-empty: the parser substitutes `ErrorPlaceholder`
  /// nodes for unparseable subtrees and keeps going. The result is `nullptr`
  /// only when the very first atom could not be produced (e.g. empty input,
  /// arena exhaustion). Subsequent calls return the cached result without
  /// re-parsing.
  AstNode* parse();

  /// Returns the accumulated parse / lex errors. Valid after `parse()`.
  const std::vector<ParseError>& errors() const noexcept { return errors_; }

 private:
  // Synchronisation context for panic-mode recovery. See parser.cpp for
  // the per-context skip-set definitions.
  enum class SyncContext : std::uint8_t {
    TopLevel = 0,   // sync to Eof only
    Paren = 1,      // sync to RParen
    CallArg = 2,    // sync to Comma or RParen
    ArrayElem = 3,  // sync to Comma, Semicolon, or RBrace
  };

  // Returns the kind of the token at `pos_`, or Eof if past end.
  TokenKind peek_kind() const noexcept;
  // Returns the kind of the token at `pos_ + offset` (still ignoring
  // whitespace because `tokens_` is the pre-filtered stream).
  TokenKind peek_kind_at(std::size_t offset) const noexcept;
  // Token offset of the `]` closing the `[` at `lbracket_offset`, or 0 when
  // the brackets never balance.
  std::size_t matching_rbracket_offset(std::size_t lbracket_offset) const noexcept;
  // Returns a const reference to the current token (or the synthesised Eof).
  const Token& peek() const noexcept;
  // Returns a const reference to a future token.
  const Token& peek_at(std::size_t offset) const noexcept;
  // Consumes and returns the current token.
  const Token& advance() noexcept;

  // Records an error at `range` with the given code. Honours the
  // `max_error_count` cap by appending a `TooManyErrors` sentinel and
  // setting `bailed_` once the threshold is reached.
  void record_error(ParseErrorCode code, TextRange range);
  // Same, but also captures the `offending_token` source span.
  void record_error_with_token(ParseErrorCode code, TextRange range, std::string_view offending);

  // Skips tokens until a sync point matching `ctx` is reached (or Eof).
  // Respects nested `(` `[` `{` so commas/semicolons inside an inner group
  // do not satisfy an outer sync. Does not consume the sync token itself.
  void skip_to_sync(SyncContext ctx) noexcept;
  // Builds an ErrorPlaceholder carrying `range`.
  AstNode* make_recovery_placeholder(TextRange range);
  // Returns `node` when non-null; otherwise recovers to `ctx` and returns a placeholder carrying `range`.
  AstNode* or_resync(AstNode* node, SyncContext ctx, TextRange range);
  // Records a token-based error, recovers to `ctx`, and returns a placeholder.
  AstNode* recover_with_placeholder(ParseErrorCode code, const Token& tok, SyncContext ctx);

  // Pratt expression parser. `min_bp` is the minimum binding power required
  // to consume a left-denotation. `ctx` is the recovery context used when an
  // error occurs inside this subexpression. Always returns a non-null node:
  // an unparseable subtree becomes an `ErrorPlaceholder`.
  AstNode* parse_expression(int min_bp, SyncContext ctx);
  // Folds the binary or `:` chain a `parse_expression` frame gathered in
  // `chain_` past `mark` into one node and stores it in `lhs`; a no-op when
  // the frame has no open chain.
  void close_chain(AstNode*& lhs, std::uint32_t mark);

  // Atom / null-denotation dispatch.
  AstNode* parse_atom(SyncContext ctx);
  // Records the refusal of a `<stem>.` name whose stem a LET / LAMBDA in scope binds.
  void check_bound_dotted_name();
  // Wraps `range` in the `_TRO_*` call a trim-reference operator denotes;
  // null on arena exhaustion.
  AstNode* wrap_trim_ref(AstNode* range, TrimRefMode mode);

  // Per-atom helpers.
  AstNode* parse_number_atom();
  AstNode* parse_bool_atom();
  AstNode* parse_string_atom();
  AstNode* parse_error_literal_atom();
  // The address glued onto a `#REF!` (`#REF!A1`, `#REF!A1:B2`, `#REF!A:A`,
  // `#REF!$1:$3`, `#REF!#REF!`): Excel's formula-bar spelling of a
  // reference whose sheet was deleted.
  struct GluedRefErrorTail {
    bool present = false;
    // False for `#REF!#REF!`.
    bool has_address = false;
    Reference first;
    Reference last;
    bool is_range = false;
  };
  // Consumes the tail glued directly onto a `#REF!` with no separating
  // token into `*tail`. Returns `base_range` extended to cover whatever was
  // consumed (or unchanged if there was no glued tail). Shared by
  // `parse_error_literal_atom` and `parse_sheet_qualified_ref`.
  TextRange consume_ref_error_glued_tail(TextRange base_range, GluedRefErrorTail* tail);
  AstNode* parse_paren_atom();
  AstNode* parse_array_literal_atom();
  AstNode* parse_at_prefix_atom(SyncContext ctx);
  AstNode* parse_unary_prefix_atom(SyncContext ctx);
  AstNode* parse_ident_or_call_or_full_col(SyncContext ctx);
  // Parses the arguments of a call whose `(` is already consumed, stopping at
  // the `)` without consuming it; an empty slot becomes a Blank literal. An
  // unclosed list is reported against `open_range` / `open_lexeme`. Returns
  // false when an argument parses to null.
  bool parse_call_args(std::vector<const AstNode*>* args, TextRange open_range, std::string_view open_lexeme);
  // `sheet` is the qualifier's name; `sheet_range` / `sheet_lexeme` are its source extent, quotes included.
  AstNode* parse_sheet_qualified_ref(std::string_view sheet, bool quoted, TextRange sheet_range,
                                     std::string_view sheet_lexeme);
  // Parses the tail of a 3-D reference `<sheet1>:<sheet2>!<cellref>`. The
  // caller has identified `sheet1` (its name and source range) and verified
  // that the current token is `Colon` followed by an `Ident` / `Bool` and
  // then `Bang`. Consumes the colon, second sheet name, bang, and cell
  // reference. Returns a `Ref3D` node, or `nullptr` on a malformed cell
  // reference after recording a diagnostic.
  AstNode* parse_3d_ref(std::string_view sheet1, TextRange sheet1_range);
  // Parses the part of a 3-D reference after its `!`: a cell, a cell range,
  // a whole-column (`A:C`) or a whole-row (`1:3`) tail. `*is_range` is set
  // when the tail names two distinct endpoints, in which case `*last` holds
  // the second. Records a diagnostic and returns false on a malformed tail.
  bool parse_3d_ref_tail(Reference* first, Reference* last, bool* is_range, TextRange* tail_range);
  // The same part as a `Ref3D` over `sheet_begin` to `sheet_end`, whose source extent starts at `start_range`.
  AstNode* parse_cells_of_span(std::string_view sheet_begin, std::string_view sheet_end, TextRange start_range);
  // Parses the tail of a cross-workbook reference, from the `!` onwards.
  // The caller has split the qualifier into its directory `path` (empty
  // when absent), `book`, `sheet` and the 3-D span's `sheet_end` (empty for
  // one sheet). An empty `sheet` is the book-scope defined-name form
  // (`Book.xlsx!Name`, `[0]!Name`). Consumes the bang and everything the
  // reference names. Returns an `ExternalRef` node, or `nullptr` on a
  // malformed tail after recording a diagnostic.
  AstNode* parse_external_ref_tail(std::string_view path, std::string_view book, std::string_view sheet,
                                   std::string_view sheet_end, TextRange start_range);
  // Parses the reference opened by the quoted qualifier at the cursor
  // (`'Sheet 1'!A1`, `'[Book.xlsx]Sheet'!A1`, `'/dir/Book.xlsx'!Name`),
  // deciding from its text and what follows the `!` whether it is local or
  // cross-workbook.
  AstNode* parse_quoted_qualifier_ref(SyncContext ctx);
  // True when the tokens from `offset` name a defined name rather than
  // cells: an identifier that does not open a whole-column pair (`A:C`).
  bool defined_name_at(std::size_t offset) const noexcept;
  // True when the token at `offset` can close a 3-D span `X:Y!`: a bare
  // sheet name or a bool word that does not open with a digit. A quoted or
  // digit-leading second sheet makes the `:` the range operator instead
  // (`Data:'Mid'!A1` is `Data` ranged with `'Mid'!A1`).
  bool sheet_span_end_at(std::size_t offset) const noexcept;
  // True when the tokens from `offset` open a sheet-qualified reference: a
  // sheet name (bare, quoted or a bool word), `!`, and a cell, range or
  // whole-column / whole-row tail.
  bool qualified_ref_at(std::size_t offset) const noexcept;
  // True when the tokens from `offset` open a sheet-qualified defined name:
  // a bare or quoted sheet name, `!`, and an identifier that names no cells
  // and opens no call (`S1:S2!SUM(1)` is refused, as Excel does).
  bool qualified_name_at(std::size_t offset) const noexcept;
  // True when the tokens from `offset` open the self-book name `[0]!Name`, not
  // a call.
  bool self_book_name_at(std::size_t offset) const noexcept;
  // True when the tokens from `offset` open a book-scope name of another
  // workbook (`[Book]!Name`), not a call.
  bool other_book_name_at(std::size_t offset) const noexcept;
  AstNode* parse_cellref_atom();
  AstNode* parse_full_row_or_number(const Token& first);

  // Parses a `LET(name, expr, [name, expr, ...], body)` invocation. Expects
  // that the caller has already identified the "LET" ident and verified the
  // next token is `(`; both tokens are still unconsumed when this is called.
  // On any validation failure the helper records a diagnostic and returns an
  // `ErrorPlaceholder` so siblings keep parsing.
  AstNode* parse_let_call(const Token& name_tok);
  // An empty slot (next token is `,`) becomes a blank literal; otherwise a call-argument expression.
  AstNode* parse_arg_or_blank();
  // After a call argument: a token other than `,`, `)` or the end is recorded as ExpectedComma and skipped to the
  // next `,` or `)` at its depth. Shared by ordinary calls, LET and LAMBDA.
  void skip_stray_after_argument();
  // Parses a `LAMBDA(p1, p2, ..., pn, body)` invocation. Same calling
  // convention as `parse_let_call`: the caller has identified the "LAMBDA"
  // ident and verified `(` follows, but neither token is consumed yet. All
  // non-final slots are bare identifier parameter names; the final slot is
  // the body expression. A zero-parameter lambda is valid: `LAMBDA(42)`
  // matches Mac Excel by parsing as the body-only form. On any validation
  // failure the helper records a diagnostic and returns an `ErrorPlaceholder`.
  AstNode* parse_lambda_call(const Token& name_tok);
  // Consumes the closing `)` of a LET/LAMBDA call and returns its range; when
  // absent, records ExpectedCloseParen and returns `call_start`.
  TextRange consume_close_paren(const TextRange& call_start, std::string_view call_name);

  // Consumes a balanced bracket group (`[` at `peek_at(lbracket_offset)`, `]` at
  // `peek_at(close_offset)`) and every token before it as a StructuredRef of
  // `table_name`, spanning from `start_range`. Records the payload byte span so
  // lexer diagnostics inside it are dropped.
  AstNode* consume_structured_ref(std::string_view table_name, const TextRange& start_range,
                                  std::size_t lbracket_offset, std::size_t close_offset);

  // Tail of an external table reference after its table name (`peek()` is the
  // `[`): an external node with a book-scope table, or the local table for
  // the formula's own book.
  AstNode* parse_external_structured_tail(std::string_view path, std::string_view book, const Token& table,
                                          TextRange start_range);

  // Slices the verbatim payload of the balanced bracket group (`[` at
  // `peek_at(lbracket_offset)`, `]` at `peek_at(close_offset)`), records its
  // byte span so lexer diagnostics inside it are dropped, consumes every token
  // through the `]` and stores the `]`'s range in `close_range`.
  std::string_view consume_bracket_payload(std::size_t lbracket_offset, std::size_t close_offset,
                                           TextRange* close_range);

  // Builds a Reference from a CellRef token's lexeme.
  bool decode_cellref_lexeme(std::string_view lex, Reference* out) noexcept;
  // Returns the column index encoded by an Ident token's letters; 0 means
  // not a valid column-letter run.
  static std::uint32_t decode_column_letters(std::string_view lex, bool* col_abs) noexcept;
  // Decodes a whole-column endpoint (`A`, `$C`) into `out`'s column fields.
  // Returns false when the token is not a valid column-letter run.
  static bool decode_full_col_endpoint(const Token& tok, Reference* out) noexcept;
  // Decodes a whole-row endpoint (`1`, `$3`) from an integer Number token
  // into `out`'s row fields. Returns false when it is not a valid row.
  static bool decode_full_row_endpoint(const Token& tok, Reference* out) noexcept;
  // True when the three tokens at `offset` are a whole-column (`A:C`) or
  // whole-row (`1:3`) pair whose endpoints both decode; fills `first` / `last`.
  bool decode_whole_axis_pair(std::size_t offset, Reference* first, Reference* last) const noexcept;
  // Builds the node for a whole-column / whole-row pair: `lhs` alone when
  // both endpoints name the same column or row, otherwise a RangeOp over
  // the two. The result spans [`lhs_range`, `rhs_range`].
  AstNode* make_whole_axis_ref(const Reference& lhs, const Reference& rhs, TextRange lhs_range, TextRange rhs_range);

  // Promotes the tokenizer-level errors into `errors_`.
  void promote_lexer_errors(const std::vector<LexerError>& lex_errors);

  // Source + token storage.
  std::string_view source_;
  Arena& arena_;
  ParserOptions opts_;

  // Filtered token stream (whitespace removed).
  std::vector<Token> tokens_;
  // Always-present synthetic Eof returned by peek/advance past end.
  Token sentinel_eof_{};

  std::size_t pos_ = 0;
  std::vector<ParseError> errors_;
  AstNode* root_ = nullptr;
  bool parsed_ = false;
  // Latched when the error-count cap is reached or recovery cannot even
  // synthesise a placeholder; once set, no further useful work happens and
  // every parse_expression call returns an `ErrorPlaceholder` immediately.
  bool bailed_ = false;
  // Current recursion depth of `parse_expression`, used to enforce
  // `ParserOptions::max_parse_depth`.
  std::uint32_t depth_ = 0;
  // True while parsing the right operand of a `:` whose left operand is a cell: a cell there closes the
  // area token before a postfix `(`.
  bool area_rhs_ = false;
  // True while parsing the right operand of a plain `:` whose left operand is an unqualified, unparenthesised
  // cell: a `#` after a bare cell there applies to the whole `cell:cell` area, so the operand yields it.
  bool area_hash_rhs_ = false;
  // The binary and `:` chains still open in the active `parse_expression`
  // frames, innermost last. Kept here rather than in each frame so a deeply
  // nested formula does not pay for them per level.
  ChainBuilder chain_;
  // LET / LAMBDA names visible at the current parse point; their views point into `source_`.
  std::vector<std::string_view> binding_scope_;

  // Byte offsets (relative to `source_.data()`) of each structured-ref
  // bracket payload the parser has consumed: `(payload_start, payload_end)`
  // pairs covering the bytes between the outer `[` and `]` (exclusive on
  // both ends). Used by lexer-error promotion to suppress tokenizer
  // diagnostics for `#`-prefixed specifiers (`#All`, `#Headers`, ...) that
  // the lexer would otherwise flag as `InvalidErrorLiteral`.
  std::vector<std::pair<std::uint32_t, std::uint32_t>> struct_ref_byte_spans_;
};

/// Strict single-shot parse for the value / dependency pipeline.
///
/// `Parser::parse()` keeps a valid *prefix* and reports the rest via
/// `errors()` (panic-mode recovery) so an editor can show diagnostics for a
/// half-typed formula. Evaluation, dependency extraction, and persistence
/// must NOT treat that recovered prefix as the user's formula — doing so
/// silently changes the cell's value and dependency set from what was
/// entered. This helper returns the root only when the parse consumed the
/// whole input cleanly (`root != nullptr && errors().empty()`); otherwise it
/// returns `nullptr`, which every caller maps to its usual hard-parse-failure
/// outcome (`#NAME?` for evaluation, "skip" for dependency extraction).
///
/// `src` must already have any leading `=` stripped. `arena` owns the
/// returned AST.
AstNode* parse_strict(std::string_view src, Arena& arena);

/// `parse_strict` under explicit parser options.
AstNode* parse_strict(std::string_view src, Arena& arena, ParserOptions opts);

/// `parse_strict` that reports why it failed. Returns the root exactly when
/// `parse_strict` would; otherwise returns nullptr and writes the first
/// recorded diagnostic to `*out` (lexer errors precede parser errors). An
/// empty `src` fails as `ExpectedExpression` at 0..0. `out` must not be null
/// and is left untouched on success.
AstNode* parse_entry_with_diagnostics(std::string_view src, Arena& arena, ParseFailure* out, ParserOptions opts = {});

/// True when `formula` (no leading `=`) parses cleanly and holds a reference
/// into a sheet other than `own_sheet` (see `references_other_sheet`, which
/// resolves sheet spellings among `sheet_list`). An empty or unparsable
/// formula yields false.
bool formula_references_other_sheet(std::string_view formula, std::string_view own_sheet,
                                    const std::vector<std::string>* sheet_list = nullptr);

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_PARSER_H_
