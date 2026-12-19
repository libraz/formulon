//
// Rewrites the `[N]` link indexes of a stored formula into the book names a
// formula bar shows, and maps a link target to the directory it displays.
//
// The parser stays free of workbook types: the link table is reached through
// `ExternalBookResolver`.

#ifndef FORMULON_PARSER_EXTERNAL_BOOK_SPELLING_H_
#define FORMULON_PARSER_EXTERNAL_BOOK_SPELLING_H_

#include <cstdint>
#include <string>
#include <string_view>

namespace formulon {
namespace parser {

/// Display parts of one external link: `path` is the directory prefix with
/// its trailing separator (empty when the link has none) and `book` the file
/// name.
struct ExternalBookDisplay {
  std::string path;
  std::string book;
};

/// Maps a 1-based link index to its display parts. `resolve` returns false
/// when no such link exists.
struct ExternalBookResolver {
  bool (*resolve)(const void* ctx, std::uint32_t index, ExternalBookDisplay* out);
  const void* ctx;
};

/// Replaces every `[N]Sheet!`, `[N]S1:S2!`, `'[N]...'!` and book-scope
/// `[N]!Name` qualifier in `stored` with its formula-bar spelling, quoted by
/// the external-qualifier rules. An index without a link is spelled as the
/// decimal book name. Bytes outside the rewritten qualifiers are kept, and
/// `[0]!Name`, structured references and string literals are left alone.
std::string spell_external_books(std::string_view stored, const ExternalBookResolver& resolver);

/// Rewrites every `[0]!Name` in `text` to `<file_name>!Name`, quoting the book
/// like a name-prefix book (`'M5 b-1.xlsx'!Name`). String literals are left
/// alone; an empty `file_name` returns `text` unchanged.
std::string spell_self_book_names(std::string_view text, std::string_view file_name);

/// Decides whether the external book `book`, qualifying the sheet `sheet`
/// (empty for a book-scope name), displays without its brackets.
struct UnbracketedBook {
  bool (*unbracketed)(const void* ctx, std::string_view book, std::string_view sheet);
  const void* ctx;
};

/// Rewrites every displayed `[Book]Sheet!`, `'[Book]Sheet'!` and book-scope
/// `[Book]!Name` qualifier in `text` for which `rule` holds to `Sheet!` or
/// `Book!Name`, quoted by the local-sheet rule. Everything else, string
/// literals and structured references included, is kept byte for byte.
std::string unbracket_external_books(std::string_view text, const UnbracketedBook& rule);

/// The inverse for entered text: `<file_name>!Name` and `'<file_name>'!Name`
/// (the book equal to `file_name` ignoring case, followed by a name rather
/// than a cell or area) become `[0]!Name`, and `[<file_name>]Sheet!ref`
/// becomes `Sheet!ref`. Everything else is kept byte for byte; an empty
/// `file_name` returns `text` unchanged.
std::string bind_self_book_names(std::string_view text, std::string_view file_name);

/// Decodes every `%XX` escape in `s`; a malformed escape is kept as written.
std::string percent_decode(std::string_view s);

/// `s` with each space as `%20` and each `%` as `%25`, every other byte verbatim.
std::string percent_encode_target(std::string_view s);

/// The directory a link target displays as a qualifier path, with its
/// trailing separator, or empty when the target has none (a relative path or
/// a bare file name). `file:` URLs are percent-decoded; a Windows drive or
/// UNC target uses backslashes. `main_root` is the drive (`C:`) or share
/// (`\\server\share`) of the book the link is read from, empty for any other
/// book; a `/`-rooted target then names a path on that root and is
/// percent-decoded.
std::string display_path_for_link_target(std::string_view target, std::string_view main_root = {});

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_EXTERNAL_BOOK_SPELLING_H_
