//
// Number-literal respelling and whitespace dropping of formula text. See `literal_spelling.h` for
// the contract.

#include "parser/literal_spelling.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "sheet_name.h"
#include "utils/double_format.h"
#include "utils/formula_text.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {
namespace {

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

// True when a token of `kind` can end an operand, making a following sign
// binary. A rejected run counts as one, so no sign after it is taken.
bool ends_operand(TokenKind kind) noexcept {
  switch (kind) {
    case TokenKind::Invalid:
    case TokenKind::Number:
    case TokenKind::String:
    case TokenKind::Bool:
    case TokenKind::ErrorLiteral:
    case TokenKind::Ident:
    case TokenKind::SheetName:
    case TokenKind::ExternalQualifier:
    case TokenKind::CellRef:
    case TokenKind::RParen:
    case TokenKind::RBrace:
    case TokenKind::RBracket:
    case TokenKind::Percent:
    case TokenKind::Hash:
      return true;
    default:
      return false;
  }
}

// Index of the nearest non-whitespace token before `i`, or `i` when none.
std::size_t previous_significant(const std::vector<Token>& tokens, std::size_t i) noexcept {
  for (std::size_t j = i; j > 0; --j) {
    if (tokens[j - 1].kind != TokenKind::Whitespace) {
      return j - 1;
    }
  }
  return i;
}

// Index of the nearest non-whitespace token after `i` (the `Eof` at worst).
std::size_t next_significant(const std::vector<Token>& tokens, std::size_t i) noexcept {
  std::size_t j = i + 1;
  while (j + 1 < tokens.size() && tokens[j].kind == TokenKind::Whitespace) {
    ++j;
  }
  return j;
}

// A number beside a `:` is a row of a row range (`1:3`), not a literal.
bool is_row_number(const std::vector<Token>& tokens, std::size_t i) noexcept {
  const std::size_t prev = previous_significant(tokens, i);
  if (prev != i && tokens[prev].kind == TokenKind::Colon) {
    return true;
  }
  const std::size_t next = next_significant(tokens, i);
  return next < tokens.size() && tokens[next].kind == TokenKind::Colon;
}

// True when the token before the number at `i` is a unary sign written
// directly against it.
bool has_touching_unary_sign(const std::vector<Token>& tokens, std::size_t i) noexcept {
  if (i == 0) {
    return false;
  }
  const Token& sign = tokens[i - 1];
  if (sign.kind != TokenKind::Plus && sign.kind != TokenKind::Minus) {
    return false;
  }
  if (sign.lexeme.data() + sign.lexeme.size() != tokens[i].lexeme.data()) {
    return false;
  }
  const std::size_t prev = previous_significant(tokens, i - 1);
  return prev == i - 1 || !ends_operand(tokens[prev].kind);
}

// `token`'s text without the quotes of a quoted sheet name.
std::string_view qualifier_text(const Token& token) noexcept {
  return token.kind == TokenKind::SheetName ? token.text : token.lexeme;
}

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

// Stored spelling of an A1 cell reference: letters upper-cased and the row
// written without leading zeros (`$a$007` -> `$A$7`).
std::string spell_cell_ref(std::string_view ref) {
  std::string out = strings::to_ascii_upper(ref);
  std::size_t row = out.find_first_of("0123456789");
  const std::size_t first_nonzero = out.find_first_not_of('0', row);
  if (row != std::string::npos && first_nonzero != std::string::npos && first_nonzero > row) {
    out.erase(row, first_nonzero - row);
  }
  return out;
}

// True when the column-shaped name at `i` is one end of a `:` whose other end
// is column-shaped too (`c:c`, `$a:B`).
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

// True when `kind` can spell a sheet before a `!`.
bool may_name_sheet(TokenKind kind) noexcept {
  return kind == TokenKind::Ident || kind == TokenKind::CellRef || kind == TokenKind::SheetName ||
         kind == TokenKind::Bool;
}

// True when token `j` follows token `i` with nothing in between.
bool touches(const std::vector<Token>& tokens, std::size_t i, std::size_t j) noexcept {
  return j < tokens.size() && tokens[i].lexeme.data() + tokens[i].lexeme.size() == tokens[j].lexeme.data();
}

// True when `token` is the `[0]` qualifier of this workbook, quoted or not.
bool is_self_book_qualifier(const Token& token) noexcept {
  return qualifier_text(token) == detail::kSelfBookBracket;
}

// What follows the `!` of a sheet qualifier.
enum class QualifiedTail : std::uint8_t { kReference, kName, kOther };

// The tail after the `!` at `bang`: a cell, column, row or spill reference, a
// name, or anything else (a call, a table, `#REF!`).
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

// The unquoted sheet qualifying the name at `i` (after its `!`): empty for a
// 3-D span or an external book, which keep the unqualified lookup; `[0]` for
// this workbook's own book qualifier.
std::string_view name_qualifier(const std::vector<Token>& tokens, std::size_t i) {
  if (i >= 2U && touches(tokens, i - 2, i - 1) && is_self_book_qualifier(tokens[i - 2])) {
    return detail::kSelfBookBracket;
  }
  // The unquoted `[0]` is three tokens: `[`, `0`, `]`.
  if (i >= 4U && tokens[i - 2].kind == TokenKind::RBracket && tokens[i - 3].kind == TokenKind::Number &&
      tokens[i - 3].lexeme == detail::kSelfBookIndex && tokens[i - 4].kind == TokenKind::LBracket &&
      touches(tokens, i - 4, i - 3) && touches(tokens, i - 3, i - 2) && touches(tokens, i - 2, i - 1)) {
    return detail::kSelfBookBracket;
  }
  if (i < 2U || !may_name_sheet(tokens[i - 2].kind) || !touches(tokens, i - 2, i - 1)) {
    return {};
  }
  // A name after `S1:S2!` is `S2`'s own, the right operand of a range; any other tail keeps the span.
  if (i >= 3U && touches(tokens, i - 3, i - 2) &&
      ((tokens[i - 3].kind == TokenKind::Colon && qualified_tail(tokens, i - 1) != QualifiedTail::kName) ||
       tokens[i - 3].kind == TokenKind::RBracket)) {
    return {};
  }
  const Token& sheet = tokens[i - 2];
  const std::string_view text = qualifier_text(sheet);
  return text.find(':') == std::string_view::npos && text.find('[') == std::string_view::npos ? text
                                                                                              : std::string_view();
}

// True when the name at `i` is qualified by this workbook: its `[0]!` or one of its sheets.
bool local_qualifier(const std::vector<Token>& tokens, std::size_t i, const EnteredNames& names) {
  const std::string_view sheet = name_qualifier(tokens, i);
  return sheet == detail::kSelfBookBracket ||
         (!sheet.empty() && !names.own(names.ctx, EnteredNameKind::kSheet, sheet, {}).spelling.empty());
}

// True when the qualified reference whose `!` is at `bang` is an operand of
// a `:` the parser takes no external reference in: the qualifier follows a
// `:`, or a `:` follows its cell, area or name.
bool is_range_operand(const std::vector<Token>& tokens, std::size_t bang) noexcept {
  if (bang >= 2U && tokens[bang - 2].kind == TokenKind::Colon && touches(tokens, bang - 2, bang - 1)) {
    return true;
  }
  std::size_t end = bang + 1;
  const auto is_colon_at = [&tokens](std::size_t at) {
    return touches(tokens, at, at + 1) && tokens[at + 1].kind == TokenKind::Colon;
  };
  if (is_colon_at(end) && touches(tokens, end + 1, end + 2) &&
      !(touches(tokens, end + 2, end + 3) && tokens[end + 3].kind == TokenKind::Bang)) {
    end += 2;
  }
  return is_colon_at(end);
}

// True when the unquoted qualifier `typed` may name an external link: no
// span, book, directory or workbook extension of its own.
bool may_name_link(std::string_view typed) noexcept {
  return !typed.empty() && typed.find_first_of(":[]/\\") == std::string_view::npos &&
         !detail::HasWorkbookExtension(typed);
}

// True when the typed qualifier `typed` is a folder and a file name: a path
// separator, a non-empty last segment, no brackets, span or workbook extension.
bool names_file_by_path(std::string_view typed) noexcept {
  const std::size_t sep = typed.find_last_of(detail::kPathSeparators);
  return sep != std::string_view::npos && sep + 1U < typed.size() &&
         typed.find_first_of(":[]") == std::string_view::npos && !detail::HasWorkbookExtension(typed);
}

// True when `tokens[i]` is a quoted path-shaped qualifier before a reference, not an operand of `:`: Excel reads
// `'a/b'!A1` as the file `b` in the folder `a/` and its sheet `b`.
bool binds_path_link(const std::vector<Token>& tokens, std::size_t i) {
  return tokens[i].kind == TokenKind::SheetName && touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::Bang &&
         names_file_by_path(tokens[i].text) && qualified_tail(tokens, i + 1) == QualifiedTail::kReference &&
         !is_range_operand(tokens, i + 1);
}

// `'<folder>[<file>]<file>'`, the link qualifier of the path-shaped `typed`.
std::string path_link_qualifier(std::string_view typed) {
  const std::size_t book_begin = typed.find_last_of(detail::kPathSeparators) + 1U;
  const std::string_view book = typed.substr(book_begin);
  std::string out = "'";
  append_quote_escaped(typed.substr(0, book_begin), out);
  out.push_back('[');
  append_quote_escaped(book, out);
  out.push_back(']');
  append_quote_escaped(book, out);
  out.push_back('\'');
  return out;
}

// True when `token` is a book-scope external qualifier, `[book]` or `'[book]'`.
bool is_book_scope_qualifier(const Token& token) noexcept {
  const std::string_view text = token.kind == TokenKind::SheetName           ? token.text
                                : token.kind == TokenKind::ExternalQualifier ? token.lexeme
                                                                             : std::string_view();
  return text.size() > 2U && text.front() == '[' && text.back() == ']';
}

// Appends `[book]sheet`, or `[book]` with no sheet, quoted when either part
// needs it.
void append_link_qualifier(std::string_view book, std::string_view sheet, std::string& out) {
  const bool quote = external_book_needs_quoting(book) || (!sheet.empty() && external_sheet_needs_quoting(sheet));
  if (quote) {
    out.push_back('\'');
  }
  out.push_back('[');
  append_quote_escaped(book, out);
  out.push_back(']');
  append_quote_escaped(sheet, out);
  if (quote) {
    out.push_back('\'');
  }
}

// `name` without a typed `_xlfn.` / `_xlfn._xlws.` / `_xlws.` storage prefix.
std::string_view without_storage_prefix(std::string_view name) noexcept {
  for (const std::string_view prefix : {kFnPrefix, kWsPrefix}) {
    if (name.size() > prefix.size() && strings::case_insensitive_starts_with(name, prefix)) {
      name.remove_prefix(prefix.size());
    }
  }
  return name;
}

// A name and the spelling every later occurrence takes.
struct Spelling {
  std::string key;
  std::string_view text;
};

const Spelling* find_spelling(const std::vector<Spelling>& spellings, std::string_view name) {
  const std::string key = strings::to_ascii_lower(name);
  for (std::size_t k = spellings.size(); k > 0; --k) {
    if (spellings[k - 1].key == key) {
      return &spellings[k - 1];
    }
  }
  return nullptr;
}

// A `(` open while the walk is inside it: a call (LET / LAMBDA bind their
// parameters) or a grouping.
struct OpenParen {
  bool let = false;
  bool lambda = false;
  std::uint32_t argument = 0;
  std::size_t scope_size = 0;
};

}  // namespace

std::string spell_number_literals(std::string_view formula) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  walk.out.reserve(formula.size());
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    // A `$` lexeme is a row anchor (`$1`), not a literal, even where no `:` follows.
    if (token.kind != TokenKind::Number || walk.brackets > 0 || is_row_number(tokens, i) ||
        token.lexeme.front() == '$') {
      continue;
    }
    std::size_t from = walk.begin_of(token);
    double value = token.number;
    if (has_touching_unary_sign(tokens, i)) {
      from -= tokens[i - 1].lexeme.size();
      if (tokens[i - 1].kind == TokenKind::Minus) {
        value = -value;
      }
    }
    walk.splice(from, walk.end_of(token), {});
    format_formula_number(walk.out, value);
  }
  return walk.finish();
}

std::string drop_unkept_whitespace(std::string_view formula) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  // Adjacency is checked by byte offset, since a run the tokenizer only
  // records as an error has no token of its own.
  walk.out.reserve(formula.size());
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    if (token.kind != TokenKind::Whitespace || walk.brackets > 0) {
      continue;
    }
    const std::size_t from = walk.begin_of(token);
    const std::size_t to = walk.end_of(token);
    const Token& next = tokens[i + 1];
    const bool before_separator =
        (next.kind == TokenKind::Comma || next.kind == TokenKind::Colon) && walk.begin_of(next) == to;
    const bool after_colon = i > 0 && tokens[i - 1].kind == TokenKind::Colon && walk.end_of(tokens[i - 1]) == from;
    walk.splice(from, to, {});
    if (to != formula.size() && !before_separator && !after_colon && walk.braces == 0) {
      // Spaces directly before a line feed go.
      const std::string_view run = token.lexeme;
      for (std::size_t k = 0; k < run.size();) {
        const std::size_t end = run[k] == ' ' ? std::min(run.find_first_not_of(' ', k), run.size()) : k + 1U;
        if (run[k] != ' ' || end == run.size() || run[end] != '\n') {
          walk.out.append(run.substr(k, end - k));
        }
        k = end;
      }
    }
  }
  return walk.finish();
}

bool has_refused_whitespace(std::string_view formula, bool (*is_function_name)(std::string_view)) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    if (token.kind != TokenKind::Whitespace || walk.brackets > 0) {
      continue;
    }
    if (token.lexeme.find_first_of("\t\r") != std::string_view::npos) {
      return true;
    }
    // An unqualified name before the run, a `(` after it.
    if (i > 0 && tokens[i + 1].kind == TokenKind::LParen &&
        (tokens[i - 1].kind == TokenKind::Ident || tokens[i - 1].kind == TokenKind::CellRef) &&
        (i < 2 || tokens[i - 2].kind != TokenKind::Bang) && is_function_name(tokens[i - 1].lexeme)) {
      return true;
    }
  }
  return false;
}

std::string spell_entered_formula(std::string_view formula) {
  return spell_number_literals(drop_unkept_whitespace(formula));
}

std::string bind_unknown_qualifiers(std::string_view formula, const UnknownQualifiers& unknown) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  walk.out.reserve(formula.size() + 8U);
  const auto replace = [&](const Token& token, std::string_view text) {
    walk.splice(walk.begin_of(token), walk.end_of(token), text);
  };
  // Books of the links this formula creates, so a later qualifier folding to one binds it too.
  std::vector<std::string> created;
  const auto bind_link = [&](std::string_view typed) {
    LinkSpelling link = unknown.link(unknown.ctx, typed);
    if (!link.book.empty()) {
      return link;
    }
    std::size_t at = sheet_names::resolve(created, typed);
    if (at == sheet_names::kNotFound) {
      at = created.size();
      created.emplace_back(typed);
    }
    return LinkSpelling{created[at], created[at]};
  };
  const auto quoted_link = [&](std::string_view typed) {
    const LinkSpelling link = bind_link(typed);
    std::string spelled = "'[";
    append_quote_escaped(link.book, spelled);
    spelled.push_back(']');
    append_quote_escaped(link.sheet, spelled);
    spelled.push_back('\'');
    return spelled;
  };
  const auto is_local = [&](std::string_view typed) { return unknown.is_local_sheet(unknown.ctx, typed); };

  std::size_t skip_to = 0;
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    const TokenKind kind = token.kind;
    if (walk.brackets > 0 || kind == TokenKind::RBracket || i < skip_to || !may_name_sheet(kind) ||
        !touches(tokens, i, i + 1)) {
      continue;
    }
    if (tokens[i + 1].kind == TokenKind::Bang) {
      const std::string_view typed = qualifier_text(token);
      if (binds_path_link(tokens, i)) {
        replace(token, path_link_qualifier(typed));
        continue;
      }
      if (kind == TokenKind::Bool || !may_name_link(typed) || is_local(typed)) {
        continue;
      }
      const QualifiedTail tail = qualified_tail(tokens, i + 1);
      if (tail == QualifiedTail::kOther) {
        continue;
      }
      if (is_range_operand(tokens, i + 1)) {
        // Excel binds a `:` operand's unknown qualifier whatever the other operand is, at entry and on open, writing
        // it quoted on the right; measured for references only.
        const bool right = i > 0 && tokens[i - 1].kind == TokenKind::Colon && touches(tokens, i - 1, i);
        if (tail != QualifiedTail::kReference && !(right && tail == QualifiedTail::kName)) {
          continue;
        }
        if (right && tail == QualifiedTail::kReference) {
          replace(token, quoted_link(typed));
          continue;
        }
      }
      const LinkSpelling link = bind_link(typed);
      std::string spelled;
      append_link_qualifier(link.book, tail == QualifiedTail::kName ? std::string_view() : link.sheet, spelled);
      replace(token, spelled);
      continue;
    }
    // `X:Y!ref`: a 3-D span when both ends are local sheets, else `X` is an operand and `Y!ref` a qualified
    // reference written quoted, `Y` as a local sheet or as the link it binds.
    if (tokens[i + 1].kind != TokenKind::Colon || kind == TokenKind::SheetName || !touches(tokens, i + 1, i + 2) ||
        !may_name_sheet(tokens[i + 2].kind) || tokens[i + 2].kind == TokenKind::SheetName ||
        !touches(tokens, i + 2, i + 3) || tokens[i + 3].kind != TokenKind::Bang) {
      continue;
    }
    // `X:Y!name` is `X` ranged with the qualified name `Y!name`, which the single-qualifier branch binds.
    if (qualified_tail(tokens, i + 3) == QualifiedTail::kName) {
      continue;
    }
    skip_to = i + 3;
    const Token& y = tokens[i + 2];
    const bool y_local = is_local(y.lexeme);
    if ((is_local(token.lexeme) && y_local) || qualified_tail(tokens, i + 3) != QualifiedTail::kReference ||
        (!y_local && (y.kind == TokenKind::Bool || !may_name_link(y.lexeme)))) {
      continue;
    }
    if (y_local) {
      std::string spelled;
      append_sheet_name_quoted_if(y.lexeme, /*quote=*/true, spelled);
      replace(y, spelled);
    } else {
      replace(y, quoted_link(y.lexeme));
    }
  }
  return walk.finish();
}

std::string bind_quoted_span_names(std::string_view formula) {
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    if (walk.brackets == 0 && binds_path_link(tokens, i)) {
      walk.splice(walk.begin_of(token), walk.end_of(token), path_link_qualifier(token.text));
      continue;
    }
    if (walk.brackets > 0 || token.kind != TokenKind::SheetName || token.text.find(':') == std::string_view::npos ||
        token.text.find_first_of("[/\\") != std::string_view::npos || !touches(tokens, i, i + 1) ||
        tokens[i + 1].kind != TokenKind::Bang || qualified_tail(tokens, i + 1) != QualifiedTail::kName ||
        (i > 0 && tokens[i - 1].kind == TokenKind::Colon && touches(tokens, i - 1, i)) ||
        is_range_operand(tokens, i + 1) || (touches(tokens, i + 2, i + 3) && tokens[i + 3].kind == TokenKind::Hash)) {
      continue;
    }
    std::string spelled;
    append_link_qualifier(token.text, {}, spelled);
    walk.splice(walk.begin_of(token), walk.end_of(token), spelled);
  }
  return walk.finish();
}

namespace {

bool EntryIsLocalSheet(const void* ctx, std::string_view typed) {
  const EnteredNames& names = *static_cast<const EnteredNames*>(ctx);
  return !names.own(names.ctx, EnteredNameKind::kSheet, typed, {}).spelling.empty();
}

LinkSpelling EntryLink(const void* ctx, std::string_view typed) {
  const EnteredNames& names = *static_cast<const EnteredNames*>(ctx);
  return names.link(names.ctx, typed);
}

}  // namespace

std::string spell_entered_names(std::string_view entered, const EnteredNames& names) {
  const std::string bound =
      names.link != nullptr
          ? bind_unknown_qualifiers(entered, UnknownQualifiers{&EntryIsLocalSheet, &EntryLink, &names})
          : std::string(entered);
  const std::string_view formula = bound;
  TokenWalk walk(formula);
  const std::vector<Token>& tokens = walk.tokens;
  walk.out.reserve(formula.size());
  const auto replace = [&](const Token& token, std::string_view text) {
    walk.splice(walk.begin_of(token), walk.end_of(token), text);
  };

  std::vector<OpenParen> parens;
  std::vector<Spelling> scope;
  OpenParen pending;
  std::size_t skip_to = 0;

  const auto local_sheet = [&](std::string_view typed) {
    return names.own(names.ctx, EnteredNameKind::kSheet, typed, {}).spelling;
  };

  while (walk.advance()) {
    const std::size_t i = walk.i;
    const Token& token = tokens[i];
    if (walk.brackets > 0 || token.kind == TokenKind::RBracket || i < skip_to) {
      continue;
    }
    const TokenKind kind = token.kind;
    if (kind == TokenKind::LParen) {
      pending.scope_size = scope.size();
      parens.push_back(pending);
      pending = OpenParen();
      continue;
    }
    if (kind == TokenKind::RParen) {
      if (!parens.empty()) {
        scope.resize(parens.back().scope_size);
        parens.pop_back();
      }
      continue;
    }
    if (kind == TokenKind::Comma && walk.braces == 0) {
      if (!parens.empty()) {
        ++parens.back().argument;
      }
      continue;
    }
    if (kind == TokenKind::ErrorLiteral) {
      replace(token, strings::to_ascii_upper(token.lexeme));
      continue;
    }

    // A sheet qualifier: `name!` or the 3-D `first:last!`.
    if (may_name_sheet(kind) && touches(tokens, i, i + 1)) {
      const TokenKind next = tokens[i + 1].kind;
      if (next == TokenKind::Bang) {
        const std::string_view typed = qualifier_text(token);
        const std::size_t name = i + 2;
        if (name < tokens.size() && tokens[name].kind == TokenKind::Ident && touches(tokens, i + 1, name) &&
            !(touches(tokens, name, name + 1) &&
              (tokens[name + 1].kind == TokenKind::LParen || tokens[name + 1].kind == TokenKind::LBracket))) {
          const std::string_view sheet = name_qualifier(tokens, name);
          const OwnName own = sheet.empty()
                                  ? OwnName()
                                  : names.own(names.ctx, EnteredNameKind::kDefinedName, tokens[name].lexeme, sheet);
          if (own.workbook_scope) {
            replace(token, detail::kSelfBookBracket);
            replace(tokens[name], own.spelling);
            skip_to = name + 1;
            continue;
          }
        }
        const std::string_view own =
            typed.find(':') == std::string_view::npos ? local_sheet(typed) : std::string_view();
        if (!own.empty()) {
          // A quoted qualifier right of `:` stays quoted, so `X:'Y'!ref` does not read back as a span.
          const bool after_colon = kind == TokenKind::SheetName && i > 0 && tokens[i - 1].kind == TokenKind::Colon &&
                                   touches(tokens, i - 1, i) && qualified_tail(tokens, i + 1) != QualifiedTail::kName;
          std::string spelled;
          append_sheet_name(own, after_colon, spelled);
          replace(token, spelled);
        }
        continue;
      }
      const bool pair_shape = next == TokenKind::Colon && touches(tokens, i + 1, i + 2) &&
                              may_name_sheet(tokens[i + 2].kind) && touches(tokens, i + 2, i + 3) &&
                              tokens[i + 3].kind == TokenKind::Bang;
      const bool span_shape = pair_shape && tokens[i + 2].kind != TokenKind::SheetName;
      // `'S1':S2!name` ranges the name `S1` with `S2!name`; the quotes stay only where the name needs them.
      if (pair_shape && kind == TokenKind::SheetName && qualified_tail(tokens, i + 3) == QualifiedTail::kName) {
        const std::string_view own = local_sheet(token.text);
        std::string spelled;
        append_sheet_name(own.empty() ? token.text : own, false, spelled);
        replace(token, spelled);
        continue;
      }
      if (span_shape && kind != TokenKind::SheetName && qualified_tail(tokens, i + 3) != QualifiedTail::kName) {
        const std::string_view first = names.own(names.ctx, EnteredNameKind::kSheet, token.lexeme, {}).spelling;
        const std::string_view last = names.own(names.ctx, EnteredNameKind::kSheet, tokens[i + 2].lexeme, {}).spelling;
        std::string first_spelled;
        std::string last_spelled;
        append_sheet_name(first, false, first_spelled);
        append_sheet_name(last, false, last_spelled);
        if (!first.empty() && !last.empty() && first_spelled == first && last_spelled == last) {
          replace(token, first);
          replace(tokens[i + 2], last);
        }
        // Any other 3-D qualifier stays as typed.
        skip_to = i + 3;
        continue;
      }
    }

    const bool qualified = i > 0 && tokens[i - 1].kind == TokenKind::Bang;
    // A name after a book-scope qualifier (`[Src2]!Name`) belongs to that book.
    // `[0]` is this workbook, so its names are read like any own name.
    if (qualified && i >= 2U && is_book_scope_qualifier(tokens[i - 2]) &&
        !(kind == TokenKind::Ident && is_self_book_qualifier(tokens[i - 2]) &&
          !(touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::LBracket))) {
      continue;
    }
    if ((kind == TokenKind::Ident || kind == TokenKind::CellRef || kind == TokenKind::Bool) &&
        touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::LParen) {
      if (qualified) {
        continue;
      }
      // A call spelled as a built-in calls the built-in, even where a LET or
      // LAMBDA name of the same spelling is in scope.
      if (kind == TokenKind::Bool) {
        replace(token, strings::to_ascii_upper(token.lexeme));
      } else if (const char* builtin = names.builtin(without_storage_prefix(token.lexeme))) {
        const std::string_view canonical(builtin);
        pending.let = canonical == "LET";
        pending.lambda = canonical == "LAMBDA";
        replace(token, canonical);
      } else if (const Spelling* param = find_spelling(scope, token.lexeme)) {
        replace(token, param->text);
      } else {
        replace(token, names.unknown_name(names.ctx, token.lexeme));
      }
      continue;
    }
    if (kind == TokenKind::Bool) {
      replace(token, strings::to_ascii_upper(token.lexeme));
      continue;
    }
    if (kind != TokenKind::Ident && kind != TokenKind::CellRef) {
      continue;
    }
    // A parameter, cell-shaped (`B1`) or not, is a whole argument of LET
    // (every other one but the last) or LAMBDA (every one but the last).
    if (!qualified && !parens.empty() && (parens.back().let || parens.back().lambda)) {
      const OpenParen& open = parens.back();
      const std::size_t prev = previous_significant(tokens, i);
      const std::size_t next = next_significant(tokens, i);
      const bool whole = prev != i &&
                         (tokens[prev].kind == TokenKind::LParen || tokens[prev].kind == TokenKind::Comma) &&
                         next < tokens.size() && tokens[next].kind == TokenKind::Comma;
      if (whole && (open.lambda || open.argument % 2U == 0U)) {
        scope.push_back(Spelling{strings::to_ascii_lower(token.lexeme), token.lexeme});
        continue;
      }
    }
    if (const Spelling* param = qualified ? nullptr : find_spelling(scope, token.lexeme)) {
      replace(token, param->text);
    } else if (kind == TokenKind::CellRef) {
      replace(token, spell_cell_ref(token.lexeme));
    } else if (is_column_endpoint(tokens, i)) {
      replace(token, strings::to_ascii_upper(token.lexeme));
    } else {
      // A table before its `[...]`, else a defined name.
      const bool table = touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::LBracket;
      const std::string_view own = table ? names.own(names.ctx, EnteredNameKind::kTable, token.lexeme, {}).spelling
                                         : names
                                               .own(names.ctx, EnteredNameKind::kDefinedName, token.lexeme,
                                                    qualified ? name_qualifier(tokens, i) : std::string_view())
                                               .spelling;
      if (!own.empty()) {
        replace(token, own);
      } else if (!table && (!qualified || local_qualifier(tokens, i, names))) {
        // An unknown name shares the workbook's first-spelling table with unknown calls.
        replace(token, names.unknown_name(names.ctx, token.lexeme));
      }
    }
  }
  return walk.finish();
}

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
  if (walk.copied == 0) {
    return std::string(formula);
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

// The token after `i` that is not whitespace.
std::size_t next_solid(const std::vector<Token>& tokens, std::size_t i) noexcept {
  ++i;
  while (i < tokens.size() && tokens[i].kind == TokenKind::Whitespace) {
    ++i;
  }
  return i;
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
  if (strings::case_insensitive_eq(name, "LET")) {
    return BindingFrame::Kind::kLet;
  }
  return strings::case_insensitive_eq(name, "LAMBDA") ? BindingFrame::Kind::kLambda : BindingFrame::Kind::kOther;
}

// True when `lexeme` is a name bound by one of the enclosing LET or LAMBDA calls in `frames`.
bool bound_by_enclosing(const std::vector<BindingFrame>& frames, std::string_view lexeme) noexcept {
  const std::string_view name = param_name_unprefixed(lexeme);
  for (const BindingFrame& frame : frames) {
    for (const std::string_view bound : frame.names) {
      if (strings::case_insensitive_eq(param_name_unprefixed(bound), name)) {
        return true;
      }
    }
  }
  return false;
}

bool ascii_alnum_or_dollar(char c) noexcept {
  return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '$';
}

// True when `c` may continue a longer token than the bare run beside a `:`.
bool joins_a_longer_token(char c) noexcept {
  return c == '.' || c == '_' || c == '\\' || static_cast<unsigned char>(c) >= 0x80U;
}

// Letters and digits of a bare `$`-marked A1 half, or false when `half` has another shape.
bool split_bare_half(std::string_view half, std::string_view* letters, std::string_view* digits) noexcept {
  std::size_t at = half.empty() || half[0] != '$' ? 0U : 1U;
  const std::size_t letters_at = at;
  while (at < half.size() && ((half[at] >= 'A' && half[at] <= 'Z') || (half[at] >= 'a' && half[at] <= 'z'))) {
    ++at;
  }
  *letters = half.substr(letters_at, at - letters_at);
  at += at < half.size() && half[at] == '$' ? 1U : 0U;
  const std::size_t digits_at = at;
  while (at < half.size() && half[at] >= '0' && half[at] <= '9') {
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
      const std::size_t after = next_solid(tokens, i);
      const bool optional = walk.brackets == 1 && frame.kind == BindingFrame::Kind::kLambda && before < tokens.size() &&
                            tokens[before].kind == TokenKind::LBracket && after < tokens.size() &&
                            tokens[after].kind == TokenKind::RBracket;
      const std::size_t opener = optional ? previous_solid(tokens, before) : before;
      const std::size_t closer = optional ? next_solid(tokens, after) : after;
      if ((walk.brackets == 0 || optional) && opener < tokens.size() &&
          (tokens[opener].kind == TokenKind::LParen || tokens[opener].kind == TokenKind::Comma) &&
          closer < tokens.size() && tokens[closer].kind == TokenKind::Comma &&
          (frame.kind == BindingFrame::Kind::kLambda || frame.arg % 2U == 0U)) {
        frame.names.push_back(token.lexeme);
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
        walk.splice(walk.begin_of(token), walk.end_of(token), std::string(token.text));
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
        walk.splice(walk.begin_of(token), walk.end_of(token), std::string(first));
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
  if (walk.copied == 0) {
    return std::string(formula);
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
