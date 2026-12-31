// Formula entry: the text Excel stores for a formula typed into a cell, or
// into a conditional-format, data-validation or defined-name field. Entry
// refuses what Excel refuses (a second leading '=', refused whitespace, a
// reference-only parameter given a value, a wrong argument count, a typed
// table name read as an R1C1 reference), binds structured references at the
// cell, falls back to R1C1 at the cell, normalises number literals and
// whitespace, and respells names and references as Excel stores them. Every
// binding enters through the C API, and the oracle harness through the same
// functions, so both store what Excel stores.

#ifndef FORMULON_EVAL_FORMULA_ENTRY_H_
#define FORMULON_EVAL_FORMULA_ENTRY_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "excel_profile.h"
#include "parser/parse_status.h"

namespace formulon {

class Arena;
class Workbook;
struct PreparedFormula;

namespace parser {
class AstNode;
}  // namespace parser

namespace eval {

/// The first spelling of each unknown function or defined name a workbook has
/// seen, keyed by the text `=` collation (`sheet_names::wide_key`: case, width
/// and kana fold, accents do not): an entered call or name takes it, as Excel
/// decides that spelling workbook-wide. Filled on first use from the
/// workbook's stored formulas in Excel's load order (defined names, then each
/// sheet in tab order, row by row), then from each entry.
class EnteredSpellings {
 public:
  /// The spelling an entered unknown call or name `typed` takes in `book`.
  std::string_view spelling(const Workbook& book, std::string_view typed);

  /// Makes `name`, a defined name's spelling, the one its unknown calls and names take from now on in `book`,
  /// as Excel keeps it after the name is deleted. Returns it.
  std::string_view adopt(const Workbook& book, std::string_view name);

 private:
  static std::string_view record(const void* self, std::string_view typed);

  // Written through the `const void*` the spelling callbacks take.
  mutable std::unordered_map<std::string, std::string> spellings_;
  bool seeded_ = false;
};

enum class EntryResult : std::uint8_t { kStored, kRefused, kInvalidUtf8 };

/// Entry of `formula` at (`sheet`, `row`, `col`) of `book`. On `kStored`,
/// `*stored` is the text to store, with one leading '='; on `kRefused`,
/// `*failure` locates the refusal in `formula`. On `kStored` a non-null
/// `parsed` receives the entry parse of the reading stored, its text the
/// normalized form that parse read (`Workbook::prepare_formula` takes it over
/// when its own text has the same body).
EntryResult enter_cell_formula(const Workbook& book, EnteredSpellings& spellings, std::size_t sheet, std::uint32_t row,
                               std::uint32_t col, std::string_view formula, std::string* stored,
                               parser::ParseFailure* failure, PreparedFormula* parsed = nullptr);

/// Entry of non-empty `formula` stored outside a cell (no structured-reference
/// binding or R1C1 fallback; defined names looked up workbook-wide). On
/// `kStored`, `*stored` is the text to store, with one leading '='. A formula
/// holding a LAMBDA is refused: Excel repairs a saved book whose rule or
/// threshold text holds one, and keeps one that calls a defined name holding it.
EntryResult enter_stored_formula(const Workbook& book, EnteredSpellings& spellings, std::string_view formula,
                                 std::string* stored, parser::ParseFailure* failure);

/// `enter_stored_formula` for a defined-name body, which may also be a bare
/// comma list of references (`Sheet1!$A$1,Sheet1!$B$1`).
EntryResult enter_name_body(const Workbook& book, EnteredSpellings& spellings, std::string_view formula,
                            std::string* stored, parser::ParseFailure* failure);

/// Why entry refuses the whitespace of `text`, over the whole of it (see `parser::has_refused_whitespace`); nullopt
/// when it does not. Built-in names are those of `book`'s host. For a reference or formula that is entered without the
/// parses above.
std::optional<parser::ParseFailure> refused_entry_whitespace(const Workbook& book, std::string_view text);

/// `formula`, a cell formula read from a file onto `sheet` of `book` opened
/// under `profile`, with the name and reference spelling entry stores; an
/// unknown function, one `profile`'s host lacks included, keeps its spelling. A name the load renamed (`folds`)
/// takes its new name, the sheet's own entry first, and a local spelling of a
/// built-in that reaches no entry takes the built-in's English name, and a
/// reversed 3-D span is written in tab order. Nothing is validated.
std::string spell_loaded_cell_formula(const Workbook& book, std::size_t sheet, const ExcelProfile& profile,
                                      const std::vector<LoadedNameFold>& folds, std::string_view formula);

/// `formula`, a validation formula read from a file into `book`, with each 3-D
/// span of this workbook written as entry writes it: in tab order, quoted as a
/// unit only when a sheet needs quotes. Everything else is kept as written.
std::string order_loaded_sheet_spans(const Workbook& book, std::string_view formula);

/// `order_loaded_sheet_spans` for a cell, table-column, defined-name or
/// conditional-format formula, where a qualifier of this workbook also keeps
/// only the quotes it needs (`'Data'!` -> `Data!`) and a span written as two
/// separately quoted sheets only those its first sheet needs
/// (`'Data':'Mid'!` -> `Data:'Mid'!`).
std::string order_loaded_qualifiers(const Workbook& book, std::string_view formula);

/// `formula`, a defined-name body of scope `local_sheet_id` read from a file,
/// with each reference to an entry of `names` the load renamed (`folds`)
/// spelled with its new name; everything else is kept as written.
std::string spell_folded_names(const Workbook& book, const std::vector<DefinedName>& names, std::int32_t local_sheet_id,
                               const std::vector<LoadedNameFold>& folds, std::string_view formula);

/// AST of ad-hoc `formula`, bound to `bound`, owned by `arena`; nullptr with
/// `*failure` located in `formula` when it does not parse.
const parser::AstNode* parse_evaluated_formula(std::string_view formula, std::string_view bound, Arena& arena,
                                               parser::ParseFailure* failure);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_FORMULA_ENTRY_H_
