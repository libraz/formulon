//
// Excel formula tokenizer.
//
// The tokenizer consumes a UTF-8 formula source and emits a vector of
// `Token` values terminated by a single `Eof` token. Errors do not halt
// tokenization: each failure is recorded in `errors()` and the offending
// run is either skipped or emitted as an `Invalid` token so the downstream
// Pratt parser can still produce partial ASTs for diagnostic purposes.
//
// Design notes:
//
//   * Whitespace is *not* collapsed: the parser needs exact runs to decide
//     whether a space is the intersection operator or ignorable indent.
//   * Offsets are in UTF-16 code units. Diagnostics remain internal until a
//     stable binding deliberately exposes them.
//   * Table-qualified structured refs (`Table[@col]`, `Table[Col1]`) are
//     *not* promoted to a dedicated token kind here; the lexer emits the
//     component punctuation tokens (`Ident LBracket ... RBracket`) and the
//     parser reinterprets them into a `StructuredRef` AST node
//     (`Parser::parse_ident_or_call_or_full_col`). This keeps the lexer
//     small and lets the parser handle the context-sensitive grammar.
//     Bare structured refs with no table name (`[@col]` on its own) bind to
//     `ParserOptions::bare_structured_ref_table`, and without one the parser
//     rejects them as `UnsupportedConstruct`.
//   * Cross-workbook qualifiers spelled bare (`[Book.xlsx]Sheet!`,
//     `[Book.xlsx]S1:S2!`, the book-scope `[Src2]!`) are one
//     `ExternalQualifier` token, scanned only where an operand may start
//     and only when the whole shape up to the `!` is present; anything
//     short of that falls back to `LBracket`, so
//     structured references and the self-book `[0]!Name` keep their
//     component punctuation. A quoted qualifier (`'/path/[Book.xlsx]My
//     Sheet'!A1`) arrives as a single SheetName token for the parser to
//     split.
//   * A bare qualifier run directly followed by `!` is a sheet qualifier
//     and is emitted as an `Ident`, whatever it would otherwise read as:
//     `S2!A1`, `2024!A1` and `R1C1!A1` all name a sheet. TRUE / FALSE stay
//     bool literals, so `TRUE!A1` is no reference. The left endpoint of a
//     3-D span (`2024:Zed!A1`) is promoted the same way unless it is
//     cell-shaped or the right endpoint opens with a digit, in which case
//     the `:` is the range operator (`S2:Zed!A1`, `Data:2024!A1`).
//   * Column-only (`A:A`) and row-only (`1:1`) references: the lexer emits
//     them as `Ident COLON Ident` and `Number COLON Number` respectively;
//     the parser promotes the adjacent tokens to full range references.

#ifndef FORMULON_PARSER_TOKENIZER_H_
#define FORMULON_PARSER_TOKENIZER_H_

#include <cstdint>
#include <string_view>
#include <vector>

#include "parser/lexer_error.h"
#include "parser/token.h"
#include "utils/arena.h"

namespace formulon {

struct LocaleFacts;

namespace parser {

/// Excel's per-formula ceiling in UTF-16 code units (Microsoft 365 Excel specifications and limits).
// @limit: excel
inline constexpr std::uint32_t kMaxFormulaLengthUtf16 = 8192;

/// Tokenizer configuration knobs. The defaults match the per-formula limits
/// enforced by Excel 365.
struct TokenizerOptions {
  /// Hard cap on input length measured in UTF-16 code units. Inputs longer
  /// than this are truncated and an `ExcessiveLength` error is recorded.
  /// The default is Excel's per-formula ceiling, the only bound on a flat
  /// operator chain.
  std::uint32_t max_formula_length_utf16 = kMaxFormulaLengthUtf16;

  /// Lexes locale-spelled text (decimal point, list and array separators,
  /// boolean and error names) when set; `nullptr` lexes the invariant form.
  const LocaleFacts* locale = nullptr;
};

/// Converts a UTF-8 formula source into a token stream.
///
/// Single-shot: call `tokens()` once to drive tokenization; subsequent calls
/// return the cached stream. `errors()` may be queried at any time after
/// `tokens()` returns.
class Tokenizer {
 public:
  /// Builds a tokenizer over `source`. `source` must outlive every read of
  /// `tokens()` / `errors()`: token `lexeme` views point into it.
  explicit Tokenizer(std::string_view source, TokenizerOptions opts = {}) noexcept;

  Tokenizer(const Tokenizer&) = delete;
  Tokenizer& operator=(const Tokenizer&) = delete;
  Tokenizer(Tokenizer&&) = delete;
  Tokenizer& operator=(Tokenizer&&) = delete;

  /// Tokenizes the source lazily on first call and returns the cached
  /// stream. The returned vector always ends with a single `Eof` token.
  const std::vector<Token>& tokens();

  /// Returns the accumulated lexer-level errors. Valid after `tokens()`.
  const std::vector<LexerError>& errors() const noexcept { return errors_; }

  /// Re-targets the tokenizer at `source`, in the state a fresh `Tokenizer`
  /// over `source` with this object's options starts in. The token and
  /// error buffers keep their capacity. Tokens, errors and arena text of the
  /// previous source are discarded: views taken from `tokens()` / `errors()`
  /// before the call must not be read after it.
  void reset(std::string_view source) noexcept;

 private:
  // Per-codepoint decode result from the UTF-8 cursor.
  struct CodepointInfo {
    std::uint32_t codepoint = 0;
    std::uint32_t byte_len = 0;
    std::uint32_t utf16_units = 0;
    bool valid = false;
  };

  // Decodes the next UTF-8 codepoint at byte offset `i` into `source_`.
  // Returns `{valid=false, byte_len=1}` for malformed bytes so the caller
  // can record an error and advance by one byte.
  inline CodepointInfo peek_codepoint(std::size_t i) const noexcept;

  // Byte offset of the last code-point boundary within `max_formula_length_utf16`
  // code units counting from `start`, or `source_.size()` when the whole input
  // fits. Scanning stops there so that one oversized token cannot run past
  // the cap: the main loop only re-checks the limit between tokens, and a
  // scanner consuming a megabyte-long string literal never re-enters it.
  std::size_t length_capped_end(std::size_t start) const noexcept;

  // Advances `byte_pos_` / UTF-16 offset / line / column bookkeeping by one
  // codepoint starting at `byte_pos_`.
  inline void advance_one();

  // Advances codepoint by codepoint until `byte_pos_` reaches `end`.
  inline void advance_to(std::size_t end);

  // Snapshots the current position as the `start` of a new token.
  inline void mark_start() noexcept;

  // Builds a TextRange covering [start_*, current]. `lexeme_from` is the
  // byte offset at which the token began.
  TextRange make_range() const noexcept;

  // Emits a token of `kind`, with `lexeme` covering [lex_start, byte_pos_).
  // Returns the pushed token, valid until the next emit.
  Token& emit(TokenKind kind, std::size_t lex_start);
  // Emits a single-codepoint token at the current cursor.
  void emit_single_char(TokenKind kind);

  // Consumes one codepoint at the cursor and records `code` over it.
  void reject_codepoint(LexerErrorCode code);

  // Emits a LexerError covering [err_start, byte_pos_).
  void record_error(LexerErrorCode code, std::size_t err_start);

  // Per-kind scanners. Each assumes `byte_pos_` points at the first byte of
  // a token matching its expected prefix.
  void scan_whitespace();
  // Scans a `quote`-delimited run with doubled-quote escapes: a string
  // literal for `"`, a quoted sheet name for `'`.
  void scan_quoted(char quote, TokenKind kind, LexerErrorCode unterminated);
  // Consumes an apostrophe inside `[...]` together with the codepoint it
  // escapes (`'#`, `''`, `'[`, `']`) as one `Ident` token, so an escaped
  // bracket never reaches the parser as bracket punctuation.
  void scan_structured_ref_escape();
  void scan_number();
  void scan_error_literal();
  void scan_ident_or_cellref_or_bool();
  // Emits the bare qualifier run at the cursor as an `Ident` when it is a
  // sheet qualifier (see the header notes). Returns false, consuming
  // nothing, otherwise.
  bool try_scan_local_sheet_qualifier();
  // Emits an `ExternalQualifier` for the `[` at the cursor when the bare
  // `[book]sheet[:sheet]!` shape, or `[book]!` with a book neither decimal
  // nor a workbook file name, follows. Returns false, consuming nothing, otherwise.
  bool try_scan_external_qualifier();
  // True when the token emitted last allows an operand to start here.
  bool at_operand_start() const noexcept;
  void scan_lt();
  void scan_gt();
  // Scans `:` or a trim-reference operator (`.:`, `:.`, `.:.`) as a `Colon`
  // carrying its `TrimRefMode`.
  void scan_colon();

  // Checks whether `word` (ASCII) is `TRUE` or `FALSE` case-insensitively.
  static bool is_bool_word(std::string_view word, bool* out) noexcept;
  // `is_bool_word`, or the locale spelling of either boolean when a locale is set.
  bool is_bool_name(std::string_view word, bool* out) const noexcept;

  // Lexes the byte at the cursor as a locale separator or a locale-decimal
  // number start. Returns false, consuming nothing, when it is neither.
  bool scan_locale_char(unsigned char c);
  // Matches `run` against the locale's error names that differ from the
  // canonical ones.
  bool match_locale_error(std::string_view run, ErrorCode* out, std::size_t* match_len) const noexcept;

  // Longest-prefix match of `run` against the error-literal catalog. On a
  // hit, writes the catalog code to `*out` and the matched byte length to
  // `*match_len` so the caller consumes only the literal and leaves any
  // trailing operator / reference (e.g. the `/2` in `#REF!/2`) for the main
  // dispatch loop.
  static bool match_error_literal(std::string_view run, ErrorCode* out, std::size_t* match_len) noexcept;

  // Classifies an identifier run as an A1 cell reference. Returns true iff
  // `run` has the shape `\$?[A-Za-z]{1,3}\$?[0-9]{1,7}` and the column /
  // row numeric values are within Excel 365 limits. When the letter run is
  // syntactically valid but the numeric run is missing, sets `*letters_only`
  // so the caller can emit an `Ident` instead.
  static bool looks_like_cellref(std::string_view run, bool* letters_only) noexcept;

  // Internal helpers ------------------------------------------------------
  static bool is_ident_start_byte(unsigned char c) noexcept;

  // Source + position state. `reset()` restores every member below except
  // `opts_` and `decimal_`, which derive from the options alone.
  std::string_view source_;
  TokenizerOptions opts_;
  std::size_t byte_pos_ = 0;
  std::uint32_t utf16_pos_ = 0;
  std::uint32_t line_ = 1;
  std::uint32_t column_ = 1;

  // Token-start snapshot (filled by `mark_start`).
  std::uint32_t start_utf16_ = 0;
  std::uint32_t start_line_ = 1;
  std::uint32_t start_column_ = 1;

  // Output buffers.
  std::vector<Token> tokens_;
  std::vector<LexerError> errors_;
  Arena arena_;
  bool done_ = false;

  // The byte offset at which the most recent token that can end a spill
  // anchor finished. Used to disambiguate a trailing `#` into the
  // spilled-range operator (OP_HASH) rather than the start of an error
  // literal. Excel accepts `#` after anything that names a reference --
  // `A1#`, `OFFSET(A1,1,0)#`, `(A4)#`, `Anchor#` -- so a `CellRef`, a
  // closing parenthesis and an identifier all arm it.
  std::size_t last_anchor_tail_end_byte_ = static_cast<std::size_t>(-1);

  // Number of `[` not yet closed by a `]`. Positive while scanning a
  // structured-reference (or external-book index) bracket payload, where
  // an apostrophe is an escape prefix rather than a sheet-name quote.
  std::uint32_t bracket_depth_ = 0;

  // Number of `{` not yet closed by a `}`; selects the array separators.
  std::uint32_t brace_depth_ = 0;

  // Decimal point of number literals: `.` unless a locale says otherwise.
  char decimal_ = '.';
};

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_TOKENIZER_H_
