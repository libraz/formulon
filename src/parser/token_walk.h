//
// The token walk the formula respelling passes share: a cursor over a
// formula's tokens that tracks bracket and brace depth and splices the
// respelt text, plus the neighbour and qualifier tests the passes ask of a
// token list.

#ifndef FORMULON_PARSER_TOKEN_WALK_H_
#define FORMULON_PARSER_TOKEN_WALK_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "parser/token.h"
#include "parser/tokenizer.h"

namespace formulon {
namespace parser {
namespace detail {

// Walks the tokens of a formula (leading `=` dropped) up to the `Eof`, tracking
// the depth of `[...]` and of `{...}` outside brackets.
struct TokenWalk {
  explicit TokenWalk(std::string_view formula);

  // Moves to the next token and updates the depths; false at the `Eof`.
  bool advance() noexcept;

  // Byte offset of `token` in the formula the walk was built from.
  std::size_t begin_of(const Token& token) const noexcept {
    return static_cast<std::size_t>(token.lexeme.data() - source.data());
  }

  // Byte offset just past `token`.
  std::size_t end_of(const Token& token) const noexcept { return begin_of(token) + token.lexeme.size(); }

  // Appends the source up to byte `from`, then `text`, and resumes copying at byte `to`.
  void splice(std::size_t from, std::size_t to, std::string_view text);

  // `splice` over the bytes of `token`.
  void replace(const Token& token, std::string_view text) { splice(begin_of(token), end_of(token), text); }

  // `out` with the rest of the source appended.
  std::string finish();

  std::string_view source;
  Tokenizer tokenizer;
  const std::vector<Token>& tokens;
  std::size_t i = static_cast<std::size_t>(-1);
  int brackets = 0;
  int braces = 0;
  // The respelt formula, filled by `splice` up to byte `copied` of the source.
  std::string out;
  std::size_t copied = 0;
};

// Index of the nearest non-whitespace token before `i`, or `i` when none.
std::size_t previous_significant(const std::vector<Token>& tokens, std::size_t i) noexcept;

// Index of the nearest non-whitespace token after `i` (the `Eof` at worst).
std::size_t next_significant(const std::vector<Token>& tokens, std::size_t i) noexcept;

// `token`'s text without the quotes of a quoted sheet name.
std::string_view qualifier_text(const Token& token) noexcept;

// True when the column-shaped name at `i` is one end of a `:` whose other end
// is column-shaped too (`c:c`, `$a:B`).
bool is_column_endpoint(const std::vector<Token>& tokens, std::size_t i) noexcept;

// True when token `j` follows token `i` with nothing in between.
bool touches(const std::vector<Token>& tokens, std::size_t i, std::size_t j) noexcept;

// What follows the `!` of a sheet qualifier.
enum class QualifiedTail : std::uint8_t { kReference, kName, kOther };

// The tail after the `!` at `bang`: a cell, column, row or spill reference, a
// name, or anything else (a call, a table, `#REF!`).
QualifiedTail qualified_tail(const std::vector<Token>& tokens, std::size_t bang);

}  // namespace detail
}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_TOKEN_WALK_H_
