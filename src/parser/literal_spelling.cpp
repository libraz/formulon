//
// Token-level respelling passes over entered formulas: number literals, whitespace, qualifiers and names. See
// `literal_spelling.h` for the contract. The token walk the passes share is in `token_walk.cpp`; the passes that order
// and quote reference spans are in `ref_order_spelling.cpp`.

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
#include "parser/token_walk.h"
#include "parser/tokenizer.h"
#include "sheet_name.h"
#include "utils/double_format.h"
#include "utils/formula_text.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {

using detail::is_column_endpoint;
using detail::next_significant;
using detail::previous_significant;
using detail::qualified_tail;
using detail::QualifiedTail;
using detail::qualifier_text;
using detail::TokenWalk;
using detail::touches;

namespace {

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

// Whether token `i` is the name of an optional LAMBDA parameter: `[name]` alone in an argument with one after it.
bool is_optional_parameter(const std::vector<Token>& tokens, std::size_t i) noexcept {
  const std::size_t open = previous_significant(tokens, i);
  const std::size_t close = next_significant(tokens, i);
  if ((tokens[i].kind != TokenKind::Ident && tokens[i].kind != TokenKind::CellRef) || open == i ||
      tokens[open].kind != TokenKind::LBracket || close >= tokens.size() || tokens[close].kind != TokenKind::RBracket) {
    return false;
  }
  const std::size_t before = previous_significant(tokens, open);
  const std::size_t after = next_significant(tokens, close);
  return before != open && (tokens[before].kind == TokenKind::LParen || tokens[before].kind == TokenKind::Comma) &&
         after < tokens.size() && tokens[after].kind == TokenKind::Comma;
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

// True when `kind` can spell a sheet before a `!`.
bool may_name_sheet(TokenKind kind) noexcept {
  return kind == TokenKind::Ident || kind == TokenKind::CellRef || kind == TokenKind::SheetName ||
         kind == TokenKind::Bool;
}

// True when `token` is the `[0]` qualifier of this workbook, quoted or not.
bool is_self_book_qualifier(const Token& token) noexcept {
  return qualifier_text(token) == detail::kSelfBookBracket;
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

// A parameter and the spelling every later occurrence takes.
struct Spelling {
  std::string_view text;
};

const Spelling* find_spelling(const std::vector<Spelling>& spellings, std::string_view name) {
  for (std::size_t k = spellings.size(); k > 0; --k) {
    if (same_param_name(spellings[k - 1].text, name)) {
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
        walk.replace(token, path_link_qualifier(typed));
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
          walk.replace(token, quoted_link(typed));
          continue;
        }
      }
      const LinkSpelling link = bind_link(typed);
      std::string spelled;
      append_link_qualifier(link.book, tail == QualifiedTail::kName ? std::string_view() : link.sheet, spelled);
      walk.replace(token, spelled);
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
      walk.replace(y, spelled);
    } else {
      walk.replace(y, quoted_link(y.lexeme));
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
      walk.replace(token, path_link_qualifier(token.text));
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
    walk.replace(token, spelled);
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
      if (walk.brackets == 1 && !parens.empty() && parens.back().lambda && is_optional_parameter(tokens, i)) {
        scope.push_back(Spelling{token.lexeme});
      }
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
      walk.replace(token, strings::to_ascii_upper(token.lexeme));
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
            walk.replace(token, detail::kSelfBookBracket);
            walk.replace(tokens[name], own.spelling);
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
          walk.replace(token, spelled);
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
        walk.replace(token, spelled);
        continue;
      }
      if (span_shape && kind != TokenKind::SheetName && qualified_tail(tokens, i + 3) != QualifiedTail::kName) {
        const std::string_view first = local_sheet(token.lexeme);
        const std::string_view last = local_sheet(tokens[i + 2].lexeme);
        std::string first_spelled;
        std::string last_spelled;
        append_sheet_name(first, false, first_spelled);
        append_sheet_name(last, false, last_spelled);
        if (!first.empty() && !last.empty() && first_spelled == first && last_spelled == last) {
          walk.replace(token, first);
          walk.replace(tokens[i + 2], last);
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
        walk.replace(token, strings::to_ascii_upper(token.lexeme));
      } else if (const char* builtin = names.builtin(without_storage_prefix(token.lexeme))) {
        const std::string_view canonical(builtin);
        pending.let = canonical == kLetFn;
        pending.lambda = canonical == kLambdaFn;
        walk.replace(token, canonical);
      } else if (const Spelling* param = find_spelling(scope, token.lexeme)) {
        walk.replace(token, param->text);
      } else {
        walk.replace(token, names.unknown_name(names.ctx, token.lexeme));
      }
      continue;
    }
    if (kind == TokenKind::Bool) {
      walk.replace(token, strings::to_ascii_upper(token.lexeme));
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
        scope.push_back(Spelling{token.lexeme});
        continue;
      }
    }
    if (const Spelling* param = qualified ? nullptr : find_spelling(scope, token.lexeme)) {
      walk.replace(token, param->text);
    } else if (kind == TokenKind::CellRef) {
      walk.replace(token, spell_cell_ref(token.lexeme));
    } else if (is_column_endpoint(tokens, i)) {
      walk.replace(token, strings::to_ascii_upper(token.lexeme));
    } else {
      // A table before its `[...]`, else a defined name.
      const bool table = touches(tokens, i, i + 1) && tokens[i + 1].kind == TokenKind::LBracket;
      const std::string_view own = table ? names.own(names.ctx, EnteredNameKind::kTable, token.lexeme, {}).spelling
                                         : names
                                               .own(names.ctx, EnteredNameKind::kDefinedName, token.lexeme,
                                                    qualified ? name_qualifier(tokens, i) : std::string_view())
                                               .spelling;
      if (!own.empty()) {
        walk.replace(token, own);
      } else if (!table && (!qualified || local_qualifier(tokens, i, names))) {
        // An unknown name shares the workbook's first-spelling table with unknown calls.
        walk.replace(token, names.unknown_name(names.ctx, token.lexeme));
      }
    }
  }
  return walk.finish();
}

}  // namespace parser
}  // namespace formulon
