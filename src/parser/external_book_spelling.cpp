#include "parser/external_book_spelling.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "sheet_name.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace parser {
namespace {

// @limit: internal
constexpr std::size_t kMaxIndexDigits = 9;

// `s` up to and including its last separator; empty when it has none.
std::string_view DirectoryPrefix(std::string_view s) noexcept {
  const std::size_t pos = s.find_last_of(detail::kPathSeparators);
  return pos == std::string_view::npos ? std::string_view() : s.substr(0, pos + 1);
}

std::string WithBackslashes(std::string_view s) {
  std::string out(s);
  for (char& c : out) {
    if (c == '/') {
      c = '\\';
    }
  }
  return out;
}

struct Qualifier {
  std::uint32_t index = 0;
  std::string_view sheet;      // empty for a book-scope name
  std::string_view sheet_end;  // empty unless 3-D
};

// True when the qualifier about to be appended to `out` opens the right operand of `:`.
bool FollowsRangeColon(const std::string& out) noexcept {
  return !out.empty() && out.back() == ':';
}

// Appends the formula-bar spelling of the qualifier `path[book]sheet` (`sheet_end` set for a span), including its
// `!`. `resolved` is false for an index with no link. A sheet-qualified one on the right of `:` is quoted
// (`A1:'[1]Nope'!B2`).
void AppendDisplayed(std::string* out, const ExternalBookDisplay& link, bool resolved, std::string_view sheet,
                     std::string_view sheet_end) {
  const bool right_operand = FollowsRangeColon(*out);
  Qualifier q;
  q.sheet = sheet;
  q.sheet_end = sheet_end;
  const bool book_scope = q.sheet.empty();
  // A resolved book with no directory and no workbook extension keeps its brackets as a book-scope name: `[Src2]!`.
  const bool bracketed = !book_scope || (resolved && link.path.empty() && !detail::HasWorkbookExtension(link.book));
  // A span is quoted when either end would need quoting as a local sheet name.
  const bool span_quoted =
      !q.sheet_end.empty() && (local_sheet_needs_quoting_a1(q.sheet) || local_sheet_needs_quoting_a1(q.sheet_end));
  bool quote = !link.path.empty() || external_book_needs_quoting(link.book) ||
               (!book_scope && (right_operand || external_sheet_needs_quoting(q.sheet) || span_quoted));
  // A bare `Book!Name` reads as a local sheet's name, so it takes that quoting.
  if (!bracketed && !quote) {
    quote = local_sheet_needs_quoting_a1(link.book);
  }
  if (quote) {
    out->push_back('\'');
    append_quote_escaped(link.path, *out);
  }
  if (!bracketed) {
    append_quote_escaped(link.book, *out);
  } else if (book_scope) {
    out->push_back('[');
    append_quote_escaped(link.book, *out);
    out->push_back(']');
  } else {
    out->push_back('[');
    if (quote) {
      append_quote_escaped(link.book, *out);
    } else {
      out->append(link.book);
    }
    out->push_back(']');
    if (quote) {
      append_quote_escaped(q.sheet, *out);
    } else {
      out->append(q.sheet);
    }
    if (!q.sheet_end.empty()) {
      out->push_back(':');
      append_quote_escaped(q.sheet_end, *out);
    }
  }
  if (quote) {
    out->push_back('\'');
  }
  out->push_back('!');
}

// Appends the formula-bar spelling of a stored qualifier, including its `!`.
void AppendSpelled(std::string* out, const Qualifier& q, const ExternalBookResolver& resolver) {
  ExternalBookDisplay link;
  const bool resolved = resolver.resolve(resolver.ctx, q.index, &link);
  if (!resolved) {
    link.path.clear();
    link.book = std::to_string(q.index);
  }
  AppendDisplayed(out, link, resolved, q.sheet, q.sheet_end);
}

// The sheet a book-level `[N]!#REF!` names: the link's file name without its extension, cut to a sheet name's
// length.
std::string BookStemSheet(std::uint32_t index, const ExternalBookResolver& resolver) {
  ExternalBookDisplay link;
  if (!resolver.resolve(resolver.ctx, index, &link)) {
    return std::to_string(index);
  }
  const std::size_t dot = link.book.rfind('.');
  const std::string_view stem =
      dot == std::string::npos || dot == 0 ? std::string_view(link.book) : std::string_view(link.book).substr(0, dot);
  return std::string(stem.substr(0, utf16_to_byte_offset_floor(stem, sheet_names::kMaxNameUnits)));
}

// Gives a book-level qualifier followed by `#REF!` at `next` the sheet Excel reads it on; `stem` holds the name.
void SheetForBookLevelRefError(std::string_view stored, std::size_t next, const ExternalBookResolver& resolver,
                               Qualifier* q, std::string* stem) {
  constexpr std::string_view kRefError = "#REF!";
  if (q->sheet.empty() && stored.substr(next, kRefError.size()) == kRefError) {
    *stem = BookStemSheet(q->index, resolver);
    q->sheet = *stem;
  }
}

// Reads `[digits]` at `pos`; returns the index after `]`, or npos.
std::size_t ParseBracketIndex(std::string_view s, std::size_t pos, std::uint32_t* index) noexcept {
  if (pos >= s.size() || s[pos] != '[') {
    return std::string_view::npos;
  }
  std::size_t i = pos + 1;
  std::uint32_t value = 0;
  while (i < s.size() && strings::is_ascii_digit(s[i])) {
    value = value * 10 + static_cast<std::uint32_t>(s[i] - '0');
    ++i;
  }
  if (i == pos + 1 || i - pos - 1 > kMaxIndexDigits || i >= s.size() || s[i] != ']') {
    return std::string_view::npos;
  }
  *index = value;
  return i + 1;
}

// Parses an unquoted qualifier at `pos` (`[N]Sheet!`, `[N]S1:S2!`, `[N]!`).
// Returns the index after its `!`, or npos.
std::size_t ParseBareQualifier(std::string_view s, std::size_t pos, Qualifier* q) noexcept {
  std::size_t i = ParseBracketIndex(s, pos, &q->index);
  if (i == std::string_view::npos) {
    return i;
  }
  if (i < s.size() && s[i] == '!') {
    q->sheet = std::string_view();
    q->sheet_end = std::string_view();
    return q->index == 0 ? std::string_view::npos : i + 1;
  }
  std::size_t end = ident_run_end(s, i);
  if (end == i) {
    return std::string_view::npos;
  }
  q->sheet = s.substr(i, end - i);
  q->sheet_end = std::string_view();
  if (end < s.size() && s[end] == ':') {
    const std::size_t second = ident_run_end(s, end + 1);
    if (second == end + 1) {
      return std::string_view::npos;
    }
    q->sheet_end = s.substr(end + 1, second - end - 1);
    end = second;
  }
  if (end >= s.size() || s[end] != '!') {
    return std::string_view::npos;
  }
  return q->index == 0 ? std::string_view::npos : end + 1;
}

// Parses a quoted qualifier whose opening quote is at `pos`. The content is
// un-doubled into `content`, which `q`'s views point into. Returns the index
// after the `!`, or npos when it is not an indexed external qualifier.
std::size_t ParseQuotedQualifier(std::string_view s, std::size_t pos, std::string* content, Qualifier* q) {
  content->clear();
  const std::size_t close = quoted_run_close(s, pos, '\'');
  if (close == std::string_view::npos) {
    return std::string_view::npos;
  }
  append_unquoted(s.substr(pos + 1, close - pos - 1), '\'', *content);
  const std::size_t after = close + 1;
  if (after >= s.size() || s[after] != '!') {
    return std::string_view::npos;
  }
  const std::string_view body(*content);
  const std::size_t rest = ParseBracketIndex(body, 0, &q->index);
  if (rest == std::string_view::npos || rest >= body.size() || q->index == 0) {
    return std::string_view::npos;
  }
  std::string_view sheets = body.substr(rest);
  if (sheets.find('[') != std::string_view::npos) {
    return std::string_view::npos;
  }
  const std::size_t colon = sheets.find(':');
  if (colon == std::string_view::npos) {
    q->sheet = sheets;
    q->sheet_end = std::string_view();
  } else {
    q->sheet = sheets.substr(0, colon);
    q->sheet_end = sheets.substr(colon + 1);
    if (q->sheet.empty() || q->sheet_end.empty()) {
      return std::string_view::npos;
    }
  }
  return after + 1;
}

// True when a defined name (not a cell, area, number or boolean) starts at
// `pos`.
bool NameStartsAt(std::string_view s, std::size_t pos) noexcept {
  const std::size_t end = ident_run_end(s, pos);
  return end > pos && !local_sheet_needs_quoting_a1(s.substr(pos, end - pos)) && (end >= s.size() || s[end] != ':');
}

// True when `c` before a `[` or a bare run makes it a continuation rather
// than the start of an operand.
bool ContinuesOperand(char c) noexcept {
  return formula_prefix_is_ident_byte(c) || c == ']' || c == ')' || c == '\'';
}

// Appends the local spelling of the sheet part `sheets` (`S` or `S1:S2`)
// followed by `!`.
void AppendLocalQualifier(std::string* out, std::string_view sheets) {
  bool quote = false;
  std::size_t begin = 0;
  while (begin <= sheets.size()) {
    std::size_t colon = sheets.find(':', begin);
    if (colon == std::string_view::npos) {
      colon = sheets.size();
    }
    quote = quote || local_sheet_needs_quoting_a1(sheets.substr(begin, colon - begin));
    begin = colon + 1;
  }
  append_sheet_name_quoted_if(sheets, quote, *out);
  out->push_back('!');
}

// `[book]` opening `content` when it names `file_name`: returns the index
// after `]`, else npos.
std::size_t SelfBookBracketEnd(std::string_view content, std::size_t pos, std::string_view file_name) noexcept {
  if (pos >= content.size() || content[pos] != '[') {
    return std::string_view::npos;
  }
  const std::size_t close = content.find(']', pos);
  if (close == std::string_view::npos ||
      !strings::case_insensitive_eq(content.substr(pos + 1, close - pos - 1), file_name)) {
    return std::string_view::npos;
  }
  return close + 1;
}

}  // namespace

std::string percent_decode(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  for (std::size_t i = 0; i < s.size(); ++i) {
    const bool escape = s[i] == '%' && i + 2 < s.size();
    const int high = escape ? strings::hex_digit_value(s[i + 1]) : -1;
    const int low = escape ? strings::hex_digit_value(s[i + 2]) : -1;
    if (high >= 0 && low >= 0) {
      out.push_back(static_cast<char>(high * 16 + low));
      i += 2;
    } else {
      out.push_back(s[i]);
    }
  }
  return out;
}

std::string percent_encode_target(std::string_view s) {
  std::string out;
  out.reserve(s.size());
  for (const char c : s) {
    if (c == ' ') {
      out.append("%20");
    } else if (c == '%') {
      out.append("%25");
    } else {
      out.push_back(c);
    }
  }
  return out;
}

namespace {

// Counts the open brackets past `c`.
void TrackBracket(char c, int& depth) {
  if (c == '[') {
    ++depth;
  } else if (c == ']' && depth > 0) {
    --depth;
  }
}

}  // namespace

std::string spell_external_books(std::string_view stored, const ExternalBookResolver& resolver) {
  if (stored.find('[') == std::string_view::npos) {
    return std::string(stored);
  }
  std::string out;
  out.reserve(stored.size() + 32);
  std::string content;
  std::string stem;
  int depth = 0;
  std::size_t i = 0;
  while (i < stored.size()) {
    const char c = stored[i];
    if (c == '\'' && depth == 0) {
      Qualifier q;
      const std::size_t next = ParseQuotedQualifier(stored, i, &content, &q);
      if (next != std::string_view::npos) {
        SheetForBookLevelRefError(stored, next, resolver, &q, &stem);
        AppendSpelled(&out, q, resolver);
        i = next;
        continue;
      }
    }
    // Copy a quoted name whole so brackets inside it are not scanned.
    if (copy_quoted_or_escaped(stored, depth > 0, i, out)) {
      continue;
    }
    if (c == '[') {
      const bool operand_position = depth == 0 && (i == 0 || !ContinuesOperand(stored[i - 1]));
      if (operand_position) {
        Qualifier q;
        const std::size_t next = ParseBareQualifier(stored, i, &q);
        if (next != std::string_view::npos) {
          SheetForBookLevelRefError(stored, next, resolver, &q, &stem);
          AppendSpelled(&out, q, resolver);
          i = next;
          continue;
        }
      }
    }
    TrackBracket(c, depth);
    out.push_back(c);
    ++i;
  }
  return out;
}

std::string spell_self_book_names(std::string_view text, std::string_view file_name) {
  if (file_name.empty() || text.find(detail::kSelfBookQualifier) == std::string_view::npos) {
    return std::string(text);
  }
  constexpr std::size_t kQualifierLen = detail::kSelfBookQualifier.size();
  std::string book;
  append_sheet_name_quoted_if(file_name, self_book_name_needs_quoting(file_name), book);
  std::string out;
  out.reserve(text.size() + book.size());
  int depth = 0;
  std::size_t i = 0;
  while (i < text.size()) {
    if (copy_quoted_or_escaped(text, depth > 0, i, out)) {
      continue;
    }
    const char c = text[i];
    if (depth == 0 && text.compare(i, kQualifierLen, detail::kSelfBookQualifier) == 0 &&
        (i == 0 || !ContinuesOperand(text[i - 1])) && NameStartsAt(text, i + kQualifierLen)) {
      out.append(book);
      out.push_back('!');
      i += kQualifierLen;
      continue;
    }
    TrackBracket(c, depth);
    out.push_back(c);
    ++i;
  }
  return out;
}

namespace {

// Appends `name` followed by `!`, quoted by the local-sheet rule.
void AppendUnbracketed(std::string_view name, std::string& out) {
  append_sheet_name_quoted_if(name, local_sheet_needs_quoting_a1(name), out);
  out.push_back('!');
}

// Appends `path[book]sheet` as `rule` shows it and returns true, or returns false to keep it as written.
bool AppendDisplayedBook(std::string_view path, std::string_view book, std::string_view sheet,
                         const BookQualifierRule& rule, std::string& out) {
  BookQualifierDisplay shown;
  if (book.empty() || !rule.display(rule.ctx, path, book, sheet, &shown)) {
    return false;
  }
  if (shown.unbracketed) {
    const std::string_view name = sheet.empty() ? book : sheet;
    append_sheet_name_quoted_if(name, unbracketed_external_needs_quoting(name), out);
    out.push_back('!');
    return true;
  }
  const std::size_t colon = sheet.find(':');
  const std::string_view first = colon == std::string_view::npos ? sheet : sheet.substr(0, colon);
  const std::string_view last = colon == std::string_view::npos ? std::string_view() : sheet.substr(colon + 1U);
  AppendDisplayed(&out, ExternalBookDisplay{std::move(shown.path), std::string(book)}, true, first, last);
  return true;
}

// True when `out` ends with `:` after a cell operand that starts at `left`, just past another book's sheet qualifier.
bool FollowsExternalCell(const std::string& out, std::size_t left) noexcept {
  if (left == std::string::npos || left + 1U >= out.size() || out.back() != ':') {
    return false;
  }
  for (std::size_t k = left; k + 1U < out.size(); ++k) {
    if (out[k] != '$' && !formula_prefix_is_ident_byte(out[k])) {
      return false;
    }
  }
  return true;
}

// True when `out` ends with `:` after a cell of this workbook (`A1`, `$F$3`, `Sheet1!F3`).
bool FollowsLocalCell(const std::string& out) noexcept {
  if (out.size() < 2U || out.back() != ':') {
    return false;
  }
  std::size_t start = out.size() - 1U;
  while (start > 0U && (out[start - 1U] == '$' || formula_prefix_is_ident_byte(out[start - 1U]))) {
    --start;
  }
  std::string cell;
  for (std::size_t k = start; k + 1U < out.size(); ++k) {
    if (out[k] != '$') {
      cell.push_back(out[k]);
    }
  }
  return is_a1_cell_shaped(cell);
}

}  // namespace

std::string display_external_books(std::string_view text, const BookQualifierRule& rule) {
  if (text.find('!') == std::string_view::npos) {
    return std::string(text);
  }
  std::string out;
  out.reserve(text.size());
  std::string content;
  // Where the operand after the last sheet qualifier of another book starts in `out`.
  std::size_t external_left = std::string::npos;
  int depth = 0;
  std::size_t i = 0;
  while (i < text.size()) {
    const char c = text[i];
    if (depth == 0 && c == '\'') {
      const std::size_t close = quoted_run_close(text, i, '\'');
      if (close != std::string_view::npos && close + 1U < text.size() && text[close + 1U] == '!') {
        content.clear();
        append_unquoted(text.substr(i + 1U, close - i - 1U), '\'', content);
        const std::string_view body(content);
        const std::size_t open = body.find('[');
        const std::size_t shut = open == std::string_view::npos ? open : body.find(']', open);
        if (shut != std::string_view::npos && body.find('[', open + 1U) > shut) {
          if (!AppendDisplayedBook(body.substr(0, open), body.substr(open + 1U, shut - open - 1U),
                                   body.substr(shut + 1U), rule, out)) {
            CopyQuotedRun(text, i, c, out);
            out.push_back('!');
          }
          external_left = shut + 1U < body.size() ? out.size() : std::string::npos;
          i = close + 2U;
          continue;
        }
        // A local sheet on the right of `:` after a cell is shown by the local rule.
        if (open == std::string_view::npos && body.find(':') == std::string_view::npos &&
            !NameStartsAt(text, close + 2U) && (FollowsExternalCell(out, external_left) || FollowsLocalCell(out))) {
          AppendUnbracketed(body, out);
          i = close + 2U;
          continue;
        }
        // A quoted book-scope `'Book'!Name` without brackets.
        if (open == std::string_view::npos && body.find_first_of("/\\:") == std::string_view::npos &&
            NameStartsAt(text, close + 2U) && AppendDisplayedBook({}, body, {}, rule, out)) {
          i = close + 2U;
          continue;
        }
      }
    }
    if (copy_quoted_or_escaped(text, depth > 0, i, out)) {
      continue;
    }
    if (depth == 0 && c == '[' && (i == 0 || !ContinuesOperand(text[i - 1]))) {
      const std::size_t close = text.find(']', i + 1U);
      if (close != std::string_view::npos && text.find('[', i + 1U) > close) {
        std::size_t j = ident_run_end(text, close + 1U);
        if (j > close + 1U && j < text.size() && text[j] == ':') {
          j = ident_run_end(text, j + 1U);
        }
        if (j < text.size() && text[j] == '!') {
          if (!AppendDisplayedBook({}, text.substr(i + 1U, close - i - 1U), text.substr(close + 1U, j - close - 1U),
                                   rule, out)) {
            out.append(text.substr(i, j + 1U - i));
          }
          external_left = j > close + 1U ? out.size() : std::string::npos;
          i = j + 1U;
          continue;
        }
      }
    }
    // A bare book-scope `Book!Name`.
    if (depth == 0 && formula_prefix_is_ident_byte(c) && (i == 0 || !ContinuesOperand(text[i - 1]))) {
      const std::size_t j = ident_run_end(text, i);
      if (j < text.size() && text[j] == '!' && NameStartsAt(text, j + 1U) &&
          AppendDisplayedBook({}, text.substr(i, j - i), {}, rule, out)) {
        i = j + 1U;
        continue;
      }
    }
    TrackBracket(c, depth);
    out.push_back(c);
    ++i;
  }
  return out;
}

std::string bind_self_book_names(std::string_view text, std::string_view file_name) {
  if (file_name.empty()) {
    return std::string(text);
  }
  std::string out;
  out.reserve(text.size());
  std::string content;
  int depth = 0;
  std::size_t i = 0;
  while (i < text.size()) {
    const char c = text[i];
    if (c == '\'' && depth == 0) {
      const std::size_t j = quoted_run_end(text, i, '\'');
      const bool closed = j - i >= 2 && text[j - 1] == '\'';
      content.clear();
      if (closed) {
        append_unquoted(text.substr(i + 1, j - i - 2), '\'', content);
      }
      if (closed && j < text.size() && text[j] == '!') {
        if (strings::case_insensitive_eq(content, file_name) && NameStartsAt(text, j + 1)) {
          out.append(detail::kSelfBookQualifier);
          i = j + 1;
          continue;
        }
        const std::size_t sheets = SelfBookBracketEnd(content, 0, file_name);
        if (sheets != std::string_view::npos && sheets < content.size()) {
          AppendLocalQualifier(&out, std::string_view(content).substr(sheets));
          i = j + 1;
          continue;
        }
      }
      out.append(text.substr(i, j - i));
      i = j;
      continue;
    }
    if (copy_quoted_or_escaped(text, depth > 0, i, out)) {
      continue;
    }
    if (depth == 0 && c == '[' && (i == 0 || !ContinuesOperand(text[i - 1]))) {
      const std::size_t sheets_begin = SelfBookBracketEnd(text, i, file_name);
      if (sheets_begin != std::string_view::npos) {
        std::size_t end = ident_run_end(text, sheets_begin);
        if (end > sheets_begin && end < text.size() && text[end] == ':') {
          const std::size_t second = ident_run_end(text, end + 1);
          end = second > end + 1 ? second : end;
        }
        if (end > sheets_begin && end < text.size() && text[end] == '!') {
          AppendLocalQualifier(&out, text.substr(sheets_begin, end - sheets_begin));
          i = end + 1;
          continue;
        }
      }
    }
    if (depth == 0 && formula_prefix_is_ident_byte(c)) {
      const std::size_t end = ident_run_end(text, i);
      if (end < text.size() && text[end] == '!' && strings::case_insensitive_eq(text.substr(i, end - i), file_name) &&
          NameStartsAt(text, end + 1)) {
        out.append(detail::kSelfBookQualifier);
        i = end + 1;
        continue;
      }
      out.append(text.substr(i, end - i));
      i = end;
      continue;
    }
    TrackBracket(c, depth);
    out.push_back(c);
    ++i;
  }
  return out;
}

std::string display_path_for_link_target(std::string_view target, std::string_view main_root, LinkPathDisplay display) {
  if (strings::starts_with(target, "file://")) {
    const std::string_view rest = target.substr(7);
    if (display == LinkPathDisplay::kMac && !rest.empty() && rest.front() != '/') {
      // Mac Excel reads the host as the first segment of a POSIX path.
      const std::string posix = "/" + percent_decode(rest);
      return std::string(DirectoryPrefix(posix));
    }
    if (!rest.empty() && rest.front() == '/') {
      // file:///<path>: a drive path, a `\\server\share` path or a POSIX absolute path.
      const std::string path = percent_decode(rest.substr(1));
      const bool drive =
          path.size() >= 3 && strings::is_ascii_alpha(path[0]) && path[1] == ':' && detail::IsPathSeparator(path[2]);
      if (drive || strings::starts_with(path, "\\\\")) {
        return WithBackslashes(DirectoryPrefix(path));
      }
      // Mac Excel shows the slashes after `file://` as one (`file://///srv/share/` -> `/srv/share/`).
      const std::string posix = percent_decode(rest);
      const std::size_t body = std::min(posix.find_first_not_of('/'), posix.size());
      return std::string(DirectoryPrefix(std::string_view(posix).substr(body - 1U)));
    }
    // file://server/share/...: a UNC path.
    const std::string path = percent_decode(rest);
    const std::string_view dir = DirectoryPrefix(path);
    if (path.empty()) {
      return std::string();
    }
    return "\\\\" + WithBackslashes(dir.empty() ? std::string_view(path) : dir) + (dir.empty() ? "\\" : "");
  }
  if (strings::starts_with(target, "http://") || strings::starts_with(target, "https://")) {
    const std::size_t host = target.find("//") + 2;
    const std::size_t last = target.find_last_of('/');
    return last >= host ? std::string(target.substr(0, last + 1)) : std::string();
  }
  if (!target.empty() && target.front() == '/') {
    // A path below a drive or share is a `file:` URL path on the root of the book it is read from.
    if (!main_root.empty() && (target.size() < 2U || target[1] != '/')) {
      return WithBackslashes(std::string(main_root) + percent_decode(DirectoryPrefix(target)));
    }
    return std::string(DirectoryPrefix(target));
  }
  return std::string();
}

}  // namespace parser
}  // namespace formulon
