//
// Excel-compatible formula-text formatter for `AstNode`.
//
// `format_formula` is the inverse of `parser::Parser::parse()` for the
// purposes of round-trip transforms: every input AST that originated from a
// well-formed formula must format to text that re-parses to a structurally
// equivalent AST (tested via `dump_sexpr` golden equivalence). Callers use
// this to write formulas back out after applying a `RefTransform`
// (sheet rename, relative shift, future row/column insert/delete).
//
// The output is *not* required to be byte-stable across reorderings of the
// arena or input variants — the only contract is round-trip equivalence,
// which means the formatter MAY emit redundant parentheses around any
// subexpression where the parent context's precedence would otherwise pull
// children apart. Adding parens never changes Excel semantics; missing
// parens for a `<` placed inside `^` would.
//
// Operator precedence (high → low) follows Excel:
//   `:`, intersect (space), union (`,`), unary `-`/`+`, `%`, `^`,
//   `*`/`/`, `+`/`-`, `&`, comparisons.
//
// The formatter is stateless and dependency-free: it does not touch the
// arena, allocate any AST, or read tokens.

#ifndef FORMULON_PARSER_AST_FORMAT_H_
#define FORMULON_PARSER_AST_FORMAT_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "excel_profile.h"
#include "parser/ast.h"

namespace formulon {
namespace parser {

/// Where a run of whitespace kept with a formula sits relative to a node.
enum class WhitespaceSlot : std::uint8_t {
  /// Before the node's own text, inside any parentheses around it.
  kBeforeText,
  /// Before the operator of a binary operation or a `:` (`index` is the
  /// operator's position in the chain) or `%`; for an intersection, the spaces beyond
  /// the one that is the operator.
  kBeforeOperator,
  /// Before a `)`: `index` 0 is a call's own, `index` i >= 1 the i-th pair
  /// printed around the node, innermost first.
  kBeforeClose,
  /// Before the `(` of the i-th pair (`index` >= 1) printed around the node,
  /// innermost first.
  kBeforeOpen,
};

/// One whitespace run: `count` repetitions of `ch` (a space or a line feed).
/// A slot may hold several runs, printed in the order they are listed.
struct WhitespaceRun {
  const AstNode* node;
  WhitespaceSlot slot;
  std::uint16_t index;
  char ch;
  std::uint8_t count;
};

/// The whitespace a formula keeps between its tokens, keyed by node. The
/// formatter prints nothing for a slot without an entry.
using FormulaWhitespace = std::vector<WhitespaceRun>;

/// The first run at `slot` / `index` of `node`, or null.
const WhitespaceRun* find_whitespace(const FormulaWhitespace& whitespace, const AstNode& node, WhitespaceSlot slot,
                                     std::uint16_t index = 0);

/// Returns an Excel-compatible textual rendering of `node`.
///
/// The returned string never carries a leading `=` — callers that need one
/// for cell-formula storage prepend it themselves. Output may contain
/// redundant parentheses to preserve operator precedence; round-trip
/// equivalence (parse → format → parse → equal AST) is the contract, not
/// byte-exact stability. `whitespace`, when given, is printed at its slots.
///
/// A name whose rest is A1 cell-shaped carries a prefix so it cannot read
/// back as a cell: a LET binding / LAMBDA parameter, and an unqualified name
/// or call name matching one in scope, as `_xlpm.B1`; every other such name
/// as `_xlnm.B2` (`Sheet1!_xlnm.B1`). A column-shaped name right of a `:`
/// whose left operand is a name prints parenthesised (`A:(B)`).
std::string format_formula(const AstNode& node, const FormulaWhitespace* whitespace = nullptr);

/// `format_formula` for a subtree whose enclosing LET / LAMBDA binds
/// `scope_names` (spelled bare or with `_xlpm.`).
std::string format_formula_in_scope(const AstNode& node, const std::vector<std::string_view>& scope_names,
                                    const FormulaWhitespace* whitespace = nullptr);

/// Excel's spelling of a binary operator (`+`, `<>`, `&`, ...).
const char* binop_token(BinOp op) noexcept;

/// Appends a sheet name, wrapped in single quotes (embedded quotes doubled)
/// when `force_quote` is set or the name needs quoting. No trailing `!`.
void append_sheet_name(std::string_view sheet, bool force_quote, std::string& out);

/// Appends a sheet name quoted exactly when `quote` is set, for callers that
/// decide quoting by a rule other than the stored-formula one. No trailing `!`.
void append_sheet_name_quoted_if(std::string_view sheet, bool quote, std::string& out);

/// Appends `s`, doubling every embedded single quote.
void append_quote_escaped(std::string_view s, std::string& out);

/// Appends the qualifier of the cross-workbook reference `node`, through
/// its `!`, as the formula bar spells it: `[Book.xlsx]Sheet!`, or one quoted
/// unit around directory, book and sheets (`'/dir/[Book.xlsx]Sheet'!`) when
/// a directory is written, the book or a sheet needs quoting, or, in A1
/// notation only, the reference spans sheets. A book-scope name prints its
/// file instead (`Book.xlsx!`, `'/dir/Book.xlsx'!`), except a book with no
/// directory that is decimal or has no workbook extension, which keeps the
/// bracketed `[1]!` / `[Src2]!` spelling (`'[My Book]'!` when it needs quoting).
void append_external_qualifier(const AstNode& node, bool r1c1, std::string& out);
/// The same for the qualifier of an external `#REF!` site (`RefErrorSite::Form::kExternal`).
void append_external_qualifier(const RefErrorSite& site, bool r1c1, std::string& out);

/// Maps a cross-workbook reference's directory and book to the 1-based
/// index of its external link, for the `[N]` a stored formula carries.
/// `index` returns 0 when no link matches. `sheet_position`, when set, gives
/// a sheet's position in that link's sheet list (`parser::kUnknownSheet` when
/// not listed); a stored span names its ends in that order.
struct ExternalBookIndexer {
  std::uint32_t (*index)(const void* ctx, std::string_view path, std::string_view book);
  const void* ctx;
  std::size_t (*sheet_position)(const void* ctx, std::string_view path, std::string_view book,
                                std::string_view sheet) = nullptr;
  /// Spells an external `#REF!` site by name instead of by link index, as an x14
  /// `xm:f` does: `'<dir>[Book.xlsx]Sheet'!#REF!`, or `Sheet!#REF!` for a site
  /// with no directory whose book and sheet are the same name. Live external
  /// references keep their `[N]`.
  bool ref_errors_by_name = false;
  /// Whether a stored `[0]!name` is written as the bare `name`, the way Excel
  /// stores a workbook-scope built-in a same-name sheet-local name hides.
  bool (*bare_self_book)(const void* ctx, std::string_view name) = nullptr;
  const void* bare_ctx = nullptr;
  /// The absolute folder and file of the book the link `path` / `book` names,
  /// or empty to keep the default spelling. Spells the folder of an external
  /// `#REF!` site written by name, and the book of a name under `names_by_path`.
  std::string (*book_path)(const void* ctx, std::string_view path, std::string_view book) = nullptr;
  const void* book_path_ctx = nullptr;
  /// Spells a book-scope external name `'<folder>/Book.xlsx'!Name`, as a
  /// legacy conditional format or validation stores it.
  bool names_by_path = false;
};

/// `base` with `ref_errors_by_name` set; `get()` is null when `base` is.
class RefErrorsByName {
 public:
  explicit RefErrorsByName(const ExternalBookIndexer* base)
      : indexer_(base != nullptr ? *base : ExternalBookIndexer{nullptr, nullptr}), present_(base != nullptr) {
    indexer_.ref_errors_by_name = true;
  }
  const ExternalBookIndexer* get() const noexcept { return present_ ? &indexer_ : nullptr; }

 private:
  ExternalBookIndexer indexer_;
  bool present_;
};

/// `base` with `names_by_path` set; `get()` is null when `base` is.
class ExternalNamesByPath {
 public:
  explicit ExternalNamesByPath(const ExternalBookIndexer* base)
      : indexer_(base != nullptr ? *base : ExternalBookIndexer{nullptr, nullptr}), present_(base != nullptr) {
    indexer_.names_by_path = true;
  }
  const ExternalBookIndexer* get() const noexcept { return present_ ? &indexer_ : nullptr; }

 private:
  ExternalBookIndexer indexer_;
  bool present_;
};

/// Parenthesis pairs to print around each node.
using ParenCounts = std::unordered_map<const AstNode*, std::uint16_t>;

/// Fills `out` with the parenthesis pairs each node of `root` prints with:
/// the pairs written around it (`AstNode::paren_depth`), or one where its
/// slot's precedence demands it. Both formatters print exactly these, and a
/// token encoder emits the same count of XLSB `PtgParen`s after the node.
void collect_parenthesized_nodes(const AstNode& root, ParenCounts& out);

/// Storage prefix a function name carries in the OOXML `<f>` element.
enum class StoragePrefixKind {
  None,      ///< Classic (pre-2007) function: no prefix.
  Xlfn,      ///< Post-2007 function: `_xlfn.` prefix.
  XlfnXlws,  ///< Worksheet-only dynamic-array function: `_xlfn._xlws.` prefix.
};

/// Spells the exact function name a stored formula carries for a call
/// written as `name`: the storage prefix plus whatever spelling Excel
/// itself stores, which is not always the one the user typed (a
/// localised formula-bar alias resolves to the invariant name).
/// Supplied by the writer for the same reason as the classifier — the
/// parser holds the name as typed and does not own the catalog.
using StorageFunctionNameSpeller = std::string (*)(std::string_view name);

/// Whether a call spelled `name` binds a built-in of `host`, the host being written for, which outranks a
/// LET / LAMBDA name of the same spelling.
struct StorageBuiltinCallTest {
  bool (*binds)(ExcelHost host, std::string_view name);
  ExcelHost host;
};

/// Like `format_formula`, but emits what a real Excel worksheet stores in
/// `<f>`:
///   * each function call's name is spelled by `spell`, which applies the
///     `_xlfn.` / `_xlfn._xlws.` prefix and resolves any spelling Excel
///     accepts but does not store;
///   * LET / LAMBDA are themselves future functions (spelled the same
///     way), and every LET binding name / LAMBDA parameter name — plus each
///     in-scope reference to one — is emitted with the `_xlpm.` prefix, once;
///     cell-shaped names follow `format_formula`'s rule.
///
/// This is the inverse of `parser::strip_storage_prefixes` for the shapes the
/// writer produces, so a save → load cycle round-trips the canonical text.
/// A written `@` is stored as `_xlfn.SINGLE(...)`, or as nothing when it is
/// one of `omitted_at` (a legacy formula's implied ones).
///
/// With an `indexer`, each cross-workbook reference names its book by link
/// index and drops the directory (`[1]Sheet!A1`, `'[1]My Sheet'!A1`,
/// `'[1]S1:S2'!A1`, `[1]!Name`); every reference must bind to a link.
/// Without one, the book is spelled as `format_formula` spells it.
/// Each of `function_values` (`NameRef`s naming a built-in used as a value,
/// `=TYPE(SUM)`) is written `_xleta.` plus the upper-cased name, or `_xludf.`
/// plus it where it is called (`(SUM)(1)` is stored `(_xludf.SUM)(1)`).
/// A call `builtin_calls` accepts is written as a function call even inside
/// the scope of a binding of the same name.
std::string format_formula_storage(const AstNode& node, StorageFunctionNameSpeller spell,
                                   const StorageBuiltinCallTest& builtin_calls,
                                   const std::vector<const AstNode*>* omitted_at = nullptr,
                                   const ExternalBookIndexer* indexer = nullptr,
                                   const std::vector<const AstNode*>* function_values = nullptr);

/// `storage` (the `format_formula_storage` form of `source`'s AST) written
/// over `source`'s own text: every byte of `source` stays as written —
/// whitespace and line breaks included — except that a token `storage`
/// spells with storage prefixes (`_xlfn.`, `_xlws.`, `_xlpm.`, `_xlnm.`,
/// `_xleta.`) takes that spelling and an `@` `storage` does not carry is
/// dropped. Returns `storage` unchanged when the two token streams differ
/// in any other way, or either fails to tokenize.
std::string respell_storage_over_source(std::string_view source, std::string_view storage);

/// True when `root` holds a local sheet qualifier written bare that A1
/// notation requires quoted (`S2!A1`, `2024!A1`, `Data:S2!A1`), or a
/// reference into another book, which storage names by index: stored
/// verbatim, that text would not read back in a file, so the writer emits
/// the storage formatter's spelling instead.
bool formula_needs_storage_spelling(const AstNode& root);

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_AST_FORMAT_H_
