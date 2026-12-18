//
// Internal helpers shared between parser.cpp, parser_atoms.cpp,
// parser_reference.cpp, and parser_let_lambda.cpp. Not a public header; do not
// include from outside src/parser/.

#ifndef FORMULON_PARSER_PARSER_DETAIL_H_
#define FORMULON_PARSER_PARSER_DETAIL_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <string_view>
#include <vector>

#include "parser/lexer_error.h"
#include "parser/parse_error.h"
#include "parser/token.h"
#include "utils/a1_ref.h"
#include "utils/strings.h"

namespace formulon {
class Arena;
class Value;

namespace parser {
class AstNode;

namespace detail {

// Binding-power constants. See parser.cpp header comment for the precedence
// table.
//
// Postfix `(` (immediately-invoked LAMBDA / curried call) sits above the
// spilled-range operator so `LAMBDA(x, x+1)(5)` and `LAMBDA(x, LAMBDA(y, x+y))
// (3)(4)` left-associate naturally without having to special-case the LHS
// shape. The Pratt loop already consumes a normal `Ident(args)` call site
// inside the atom dispatcher, so this rule only fires when the most recent
// LHS is an already-parsed expression (a Lambda atom, a parenthesised
// expression, or a previous LambdaCall).
inline constexpr int kBpPostfixCall = 95;
// Postfix `#` (spilled-range operator) sits above `:` so that `=A1:B2#`
// parses as `RangeOp(A1, SpillRef(B2))`; the `:` RHS shape check then
// rejects the SpillRef since spill anchors are single cells, never range
// endpoints.
inline constexpr int kBpPostfixHash = 90;
inline constexpr int kBpRange = 80;
// Space-as-intersection sits below `:` (range) and above prefix unary, matching
// Excel's precedence table. The token only retains binding power when it sits
// between two reference-shaped operands; see the whitespace-retention pass in
// `Parser::parse()`.
inline constexpr int kBpIntersect = 75;
inline constexpr int kBpUnaryPrefix = 70;
inline constexpr int kBpPostfixPercent = 60;
inline constexpr int kBpPow = 50;
inline constexpr int kBpMulDiv = 40;
inline constexpr int kBpAddSub = 30;
inline constexpr int kBpConcat = 20;
inline constexpr int kBpComparison = 10;
// `@` (implicit-intersection prefix) binds tighter than every arithmetic /
// comparison operator but looser than the reference operators (`:` range,
// space intersect, `#` spill). So `=@D3:D5*2` parses as `(@D3:D5)*2` — the
// `@` first binds the whole reference `D3:D5`, then the intersected scalar
// is multiplied — matching Mac Excel 365. Sitting above `kBpPostfixPercent`
// keeps `@A1%` / `@A1^2` as `(@A1)%` / `(@A1)^2`, and below `kBpIntersect`
// lets the operand absorb `:` / space so `@A1:B2` is `@(A1:B2)`.
inline constexpr int kBpAtPrefix = 65;

// UTF-8 spellings of U+3000 (ideographic space) and U+FEFF (byte-order mark).
inline constexpr std::string_view kIdeographicSpace = "\xE3\x80\x80";
inline constexpr std::string_view kUtf8Bom = "\xEF\xBB\xBF";

// Directory separators accepted in an external workbook path.
inline constexpr std::string_view kPathSeparators = "/\\";
inline bool IsPathSeparator(char c) noexcept {
  return kPathSeparators.find(c) != std::string_view::npos;
}

// Book index, `[index]` and `[index]!` spellings of the formula's own workbook
// in a stored defined-name reference (`[0]!Name`).
inline constexpr std::string_view kSelfBookIndex = "0";
inline constexpr std::string_view kSelfBookBracket = "[0]";
inline constexpr std::string_view kSelfBookQualifier = "[0]!";

// Sentinel for a lexer error with no source byte position.
inline constexpr std::uint32_t kNoBytePos = 0xFFFFFFFFU;

// True for the token shape `[ Number ] !` that opens a workbook-index qualifier.
inline constexpr bool IsBookIndexQualifier(TokenKind first, TokenKind second, TokenKind third,
                                           TokenKind fourth) noexcept {
  return first == TokenKind::LBracket && second == TokenKind::Number && third == TokenKind::RBracket &&
         fourth == TokenKind::Bang;
}

// ASCII space, tab, CR and LF: the formula whitespace Excel accepts.
inline constexpr bool IsFormulaWhitespace(char c) noexcept {
  return c == ' ' || c == '\t' || c == '\r' || c == '\n';
}

// True when `names` holds `name` under ASCII case folding.
template <typename Names>
inline bool ContainsNameIgnoreCase(const Names& names, std::string_view name) noexcept {
  for (const std::string_view existing : names) {
    if (strings::case_insensitive_eq(existing, name)) {
      return true;
    }
  }
  return false;
}

// True when every byte of `text` is an ASCII digit (vacuously for empty text).
inline bool IsAllAsciiDigits(std::string_view text) noexcept {
  for (const char c : text) {
    if (!strings::is_ascii_digit(c)) {
      return false;
    }
  }
  return true;
}

// Decodes a column-letter run (ASCII letters, either case) to a 1-based column
// index. Returns 0 for an empty run, a non-letter, or a column past a1::kMaxCols.
inline std::uint32_t DecodeColumnLetters(std::string_view letters) noexcept {
  std::size_t pos = 0;
  std::uint32_t col = 0;
  if (!a1::parse_column_letters(letters, &pos, &col) || pos != letters.size() || col > a1::kMaxCols) {
    return 0;
  }
  return col;
}

// Byte length of the bare qualifier run starting at `pos` of `text`: ASCII
// letters, digits, `.`, `_` and non-ASCII characters other than U+3000 and
// U+FEFF. It is the shape of an unquoted local sheet qualifier and of the
// book and sheet parts of an unquoted cross-workbook qualifier.
inline std::size_t BareQualifierRunLength(std::string_view text, std::size_t pos) noexcept {
  std::size_t i = pos;
  while (i < text.size()) {
    const unsigned char c = static_cast<unsigned char>(text[i]);
    if (c < 0x80) {
      if (!strings::is_ascii_alpha(static_cast<char>(c)) && !strings::is_ascii_digit(static_cast<char>(c)) &&
          c != '.' && c != '_') {
        break;
      }
      ++i;
      continue;
    }
    const std::string_view rest = text.substr(i);
    if (rest.substr(0, kIdeographicSpace.size()) == kIdeographicSpace || rest.substr(0, kUtf8Bom.size()) == kUtf8Bom) {
      break;
    }
    ++i;
  }
  return i - pos;
}

// True when `name` ends with a workbook file extension (ASCII
// case-insensitive): what marks `Book.xlsx!Name` as a book-scope name of
// another workbook rather than a name local to a sheet.
inline bool HasWorkbookExtension(std::string_view name) noexcept {
  constexpr std::string_view kExtensions[] = {".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx",
                                              ".xltm", ".xlt",  ".xlam", ".xla"};
  for (const std::string_view ext : kExtensions) {
    if (name.size() > ext.size() && strings::case_insensitive_ends_with(name, ext)) {
      return true;
    }
  }
  return false;
}

// Decodes a run of ASCII decimal digits into an unsigned magnitude,
// stopping accumulation the moment the running value exceeds `limit`.
// This guards `std::uint64_t` accumulation against wraparound on
// pathological inputs (e.g. a 20-digit row literal): once the value is
// already past any valid row/column limit, further digits cannot change
// that outcome, so there is no need to keep multiplying toward overflow.
// The caller only needs to know whether the result exceeds `limit`, which
// stays true for the returned value even though it is not the exact
// decoded magnitude of arbitrarily long digit runs. `digits` must contain
// only ASCII '0'-'9' characters; the caller validates that beforehand.
inline std::uint64_t DecodeDigitRunClamped(std::string_view digits, std::uint64_t limit) noexcept {
  std::uint64_t value = 0;
  for (char c : digits) {
    if (value > limit) {
      break;
    }
    value = value * 10u + static_cast<std::uint32_t>(c - '0');
  }
  return value;
}

// Splits a whole run of the shape `$?letters$?digits` (1..kMaxColumnLetters
// ASCII letters, any number of digits) into its letters and digits. False
// when the run has another shape; the grid bounds stay with the caller.
inline bool SplitA1Run(std::string_view run, std::string_view* letters, std::string_view* digits, bool* col_abs,
                       bool* row_abs) noexcept {
  std::size_t i = 0;
  *col_abs = i < run.size() && run[i] == '$';
  i += *col_abs ? 1U : 0U;
  const std::size_t letters_begin = i;
  while (i < run.size() && strings::is_ascii_alpha(run[i])) {
    ++i;
  }
  const std::size_t letters_len = i - letters_begin;
  if (letters_len == 0 || letters_len > a1::kMaxColumnLetters) {
    return false;
  }
  *row_abs = i < run.size() && run[i] == '$';
  i += *row_abs ? 1U : 0U;
  const std::size_t digits_begin = i;
  while (i < run.size() && strings::is_ascii_digit(run[i])) {
    ++i;
  }
  if (i != run.size()) {
    return false;
  }
  *letters = run.substr(letters_begin, letters_len);
  *digits = run.substr(digits_begin);
  return true;
}

// Builds a TextRange that spans from `a.start` (using a's line/column) to
// `b.end`. Used to attach a source span to a node assembled from children.
inline TextRange SpanRange(TextRange a, TextRange b) noexcept {
  TextRange r;
  r.start = a.start;
  r.end = b.end;
  r.line = a.line;
  r.column = a.column;
  return r;
}

/// A literal node holding `v` and spanning `range`; null on allocation failure.
AstNode* make_literal_at(Arena& arena, Value v, TextRange range);

/// The parse-error code a lexer diagnostic is reported under.
ParseErrorCode PromoteLexerCode(LexerErrorCode lc) noexcept;

/// Drops layout whitespace from `raw` into `tokens`, keeping runs that can be an
/// intersection operator, then reclassifies cell-shaped function names.
void FilterWhitespaceTokens(const std::vector<Token>& raw, std::vector<Token>& tokens);

/// A LIFO stack for tree walks: the first 32 entries live inline, later ones
/// in a vector, so a typical formula's walk does not allocate. `back()` is
/// invalidated by the next `push_back`.
template <typename T>
class InlineStack {
 public:
  bool empty() const noexcept { return size_ == 0; }
  std::size_t size() const noexcept { return size_; }
  T& back() noexcept { return size_ <= kInline ? inline_[size_ - 1] : spill_[size_ - 1 - kInline]; }
  void push_back(const T& value) {
    if (size_ < kInline) {
      inline_[size_] = value;
    } else {
      spill_.push_back(value);
    }
    ++size_;
  }
  void pop_back() noexcept {
    --size_;
    if (size_ >= kInline) {
      spill_.pop_back();
    }
  }

 private:
  static constexpr std::size_t kInline = 32;
  std::array<T, kInline> inline_;  // entries at or past size_ are never read
  std::vector<T> spill_;
  std::size_t size_ = 0;
};

}  // namespace detail
}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_PARSER_DETAIL_H_
