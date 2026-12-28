#include "eval/formula_entry.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry_r1c1.h"
#include "eval/formula_localize.h"
#include "excel_locale.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/literal_spelling.h"
#include "parser/parse_error.h"
#include "parser/structured_ref_payload.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/double_parse.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using parser::AstNode;
using parser::ParseErrorCode;
using parser::ParseFailure;

bool is_builtin_function_name(std::string_view name) {
  return resolve_builtin_function_name(name) != nullptr;
}

std::string with_formula_prefix(std::string_view text) {
  if (!text.empty() && text.front() == '=') {
    return std::string(text);
  }
  std::string out;
  out.reserve(text.size() + 1U);
  out += '=';
  out.append(text);
  return out;
}

// Where entered text is spelled: the workbook, its unknown-function
// spellings, the sheet a defined name is looked up from, or `kNoSheet`, and
// for a formula read from a file the locale it is opened under.
struct EntrySpellingContext {
  const Workbook* book;
  EnteredSpellings* spellings;
  std::size_t sheet;
  std::optional<ExcelLocale> loaded_in = std::nullopt;
  const std::vector<LoadedNameFold>* folds = nullptr;
};

// Whether a name stored with scope `id` is in scope `local` (a sheet index, or
// negative for workbook scope).
bool in_scope(std::int32_t id, std::int32_t local) {
  return local < 0 ? id < 0 : id == local;
}

// The rename a load made of the entry spelled `typed` in scope `local` (a
// sheet index, or negative for workbook scope), or nullptr.
const LoadedNameFold* folded_name(const std::vector<LoadedNameFold>* folds, std::string_view typed,
                                  std::int32_t local) {
  if (folds == nullptr) {
    return nullptr;
  }
  for (const LoadedNameFold& fold : *folds) {
    if (in_scope(fold.local_sheet_id, local) && sheet_names::equal(fold.typed, typed)) {
      return &fold;
    }
  }
  return nullptr;
}

// The defined name `typed` reaches in scope `local` (a sheet index, or negative
// for workbook scope) under the `=` collation fold the name table keys by, or
// with `builtin` the `_xlnm.` name.
const DefinedName* scoped_name(const Workbook& book, std::string_view typed, std::int32_t local, bool builtin) {
  for (const DefinedName& name : book.defined_names()) {
    if (!in_scope(name.local_sheet_id, local)) {
      continue;
    }
    std::string_view stored = name.name;
    if (builtin) {
      if (!strings::case_insensitive_starts_with(stored, parser::kNamePrefix)) {
        continue;
      }
      stored.remove_prefix(parser::kNamePrefix.size());
    }
    if (sheet_names::wide_equal(stored, typed)) {
      return &name;
    }
  }
  return nullptr;
}

// The workbook's own spelling of the sheet, defined name or table `typed` names.
parser::OwnName own_entry_name(const void* ctx, parser::EnteredNameKind kind, std::string_view typed,
                               std::string_view sheet) {
  const auto& entry = *static_cast<const EntrySpellingContext*>(ctx);
  const Workbook& book = *entry.book;
  switch (kind) {
    case parser::EnteredNameKind::kSheet: {
      const Sheet* found = book.sheet_by_name(typed);
      return {found != nullptr ? std::string_view(found->name()) : std::string_view()};
    }
    case parser::EnteredNameKind::kTable: {
      const std::size_t index = sheet_names::resolve_table(book.tables(), typed);
      return {index != sheet_names::kNotFound ? std::string_view(book.tables()[index].display_name)
                                              : std::string_view()};
    }
    case parser::EnteredNameKind::kDefinedName:
      break;
  }
  // A typed built-in name without its `_xlnm.` prefix reaches the visible
  // built-in, and a stored exact spelling wins; in a file, only where the
  // opening locale spells that built-in in English, and a name the load
  // renamed is reached by its old spelling. Unqualified, a sheet-local name
  // hides a workbook one; a qualified name its sheet does not define is read
  // at workbook scope. A built-in that resolves to nothing still takes its
  // canonical spelling; in a file, its English one.
  const bool reaches_builtin =
      !entry.loaded_in.has_value() || !bare_builtin_defined_name(*entry.loaded_in, typed).empty();
  const auto reached = [&](std::int32_t scope, bool builtin) -> std::string_view {
    if (const DefinedName* name = scoped_name(book, typed, scope, builtin)) {
      return name->name;
    }
    const LoadedNameFold* fold = builtin ? nullptr : folded_name(entry.folds, typed, scope);
    return fold != nullptr ? std::string_view(fold->stored) : std::string_view();
  };
  std::string_view unbound = builtin_defined_name(typed);
  if (unbound.empty() && entry.loaded_in.has_value()) {
    unbound = entered_builtin_defined_name(*entry.loaded_in, typed);
  }
  if (sheet == "[0]") {
    // This workbook's own book: workbook scope, else the lowest sheet's local.
    for (const bool builtin : {false, reaches_builtin}) {
      if (const std::string_view name = reached(-1, builtin); !name.empty()) {
        return {name, true};
      }
    }
    for (const bool builtin : {false, reaches_builtin}) {
      for (std::size_t scope = 0; scope < book.sheet_count(); ++scope) {
        if (const std::string_view name = reached(static_cast<std::int32_t>(scope), builtin); !name.empty()) {
          return {name, true};
        }
      }
    }
    return {unbound};
  }
  if (!sheet.empty()) {
    const std::size_t qualifier = book.sheet_index_by_name(sheet);
    if (qualifier != Workbook::kNoSheet) {
      for (const bool builtin : {false, reaches_builtin}) {
        if (const std::string_view name = reached(static_cast<std::int32_t>(qualifier), builtin); !name.empty()) {
          return {name};
        }
      }
      for (const bool builtin : {false, reaches_builtin}) {
        if (const std::string_view name = reached(-1, builtin); !name.empty()) {
          return {name, true};
        }
      }
    }
    return {unbound};
  }
  const auto local = entry.sheet != Workbook::kNoSheet ? static_cast<std::int32_t>(entry.sheet) : -1;
  for (const bool builtin : {false, reaches_builtin}) {
    for (const std::int32_t scope : {local, -1}) {
      if (const std::string_view name = reached(scope, builtin); !name.empty()) {
        return {name};
      }
    }
  }
  return {unbound};
}

// Where a defined-name body read from a file is spelled: the names being
// installed, the renames the load made, and the body's own scope.
struct FoldedNameContext {
  const Workbook* book;
  const std::vector<DefinedName>* names;
  const std::vector<LoadedNameFold>* folds;
  std::int32_t local;
};

// The entry of `names` spelled `typed` in scope `local`, or nullptr.
const DefinedName* listed_name(const std::vector<DefinedName>& names, std::string_view typed, std::int32_t local) {
  for (const DefinedName& name : names) {
    if (in_scope(name.local_sheet_id, local) && sheet_names::wide_equal(name.name, typed)) {
      return &name;
    }
  }
  return nullptr;
}

// The new name of the renamed entry a body's `typed` reaches; empty when it
// reaches an entry kept under its spelling, a renamed one nowhere, or is no
// defined name.
parser::OwnName folded_entry_name(const void* ctx, parser::EnteredNameKind kind, std::string_view typed,
                                  std::string_view sheet) {
  const auto& entry = *static_cast<const FoldedNameContext*>(ctx);
  if (kind != parser::EnteredNameKind::kDefinedName) {
    return {};
  }
  std::int32_t local = entry.local;
  if (!sheet.empty()) {
    const std::size_t qualifier = entry.book->sheet_index_by_name(sheet);
    if (qualifier == Workbook::kNoSheet) {
      return {};
    }
    local = static_cast<std::int32_t>(qualifier);
  }
  for (const std::int32_t scope : {local, -1}) {
    if (listed_name(*entry.names, typed, scope) != nullptr) {
      return {};
    }
    if (const LoadedNameFold* fold = folded_name(entry.folds, typed, scope)) {
      return {fold->stored, !sheet.empty() && scope < 0};
    }
    if (scope < 0) {
      break;
    }
  }
  return {};
}

const char* no_builtin_function(std::string_view) {
  return nullptr;
}

parser::OwnName no_entry_name(const void*, parser::EnteredNameKind, std::string_view, std::string_view) {
  return {};
}

// The extension-less external link an unknown sheet qualifier `typed` folds to.
parser::LinkSpelling entry_link_spelling(const void* ctx, std::string_view typed) {
  const auto& entry = *static_cast<const EntrySpellingContext*>(ctx);
  parser::LinkSpelling link;
  (void)entry.book->extensionless_link_spelling(typed, &link.book, &link.sheet);
  return link;
}

std::string_view entry_unknown_name(const void* ctx, std::string_view typed) {
  const auto& entry = *static_cast<const EntrySpellingContext*>(ctx);
  // A call of a defined name in reach, or of a built-in name, takes the name's spelling ahead of any earlier one.
  const std::string_view defined = own_entry_name(ctx, parser::EnteredNameKind::kDefinedName, typed, {}).spelling;
  if (!defined.empty()) {
    return entry.spellings->adopt(*entry.book, defined);
  }
  return entry.spellings->spelling(*entry.book, typed);
}

std::string_view kept_unknown_name(const void*, std::string_view typed) {
  return typed;
}

// Tab position of `sheet` in this workbook (empty `book`) or in the cached
// sheet list of the external link `path` / `book` names, when that list was loaded.
std::size_t entry_sheet_position(const void* ctx, std::string_view path, std::string_view book,
                                 std::string_view sheet) {
  const Workbook& wb = *static_cast<const Workbook*>(ctx);
  if (book.empty()) {
    const std::size_t index = wb.sheet_index_by_name(sheet);
    return index != Workbook::kNoSheet ? index : parser::kUnknownSheet;
  }
  const ExternalLinkRecord* link = wb.find_external_link(path, book);
  const std::uint32_t index = link != nullptr ? link->book.sheet_index(sheet) : ExternalBook::kNoSheet;
  // A name added by entry has no known tab position.
  return index != ExternalBook::kNoSheet && index < link->book.entered_from ? index : parser::kUnknownSheet;
}

// Entered formula `text` with the name and reference spelling Excel stores,
// defined names looked up from `sheet` (`Workbook::kNoSheet` for none), and
// each 3-D span in tab order.
std::string spell_entered_names_in(const Workbook& book, EnteredSpellings& spellings, std::size_t sheet,
                                   std::string_view text) {
  const EntrySpellingContext ctx{&book, &spellings, sheet};
  const parser::EnteredNames names{&entered_builtin_spelling, &own_entry_name, &entry_unknown_name, &ctx,
                                   &entry_link_spelling};
  return parser::order_sheet_spans(parser::spell_entered_names(text, names),
                                   parser::SheetOrder{&entry_sheet_position, &book});
}

// `code` over `range`, with its default message.
ParseFailure failure_at(ParseErrorCode code, parser::TextRange range) {
  return ParseFailure{code, range, parser::default_message(code)};
}

// `code` over the whole of `text`.
ParseFailure whole_text_failure(ParseErrorCode code, std::string_view text) {
  parser::TextRange whole;
  whole.end = utf16_units_in(text);
  return failure_at(code, whole);
}

// UTF-16 code units of the text ahead of `body`, a suffix of `text`.
std::uint32_t prefix_units(std::string_view text, std::string_view body) {
  return utf16_units_in(text.substr(0, text.size() - body.size()));
}

// The call in `node` that takes `arg` as one of its arguments.
const AstNode* call_taking(const AstNode& node, const AstNode* arg) {
  if (node.kind() == parser::NodeKind::Call) {
    for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
      if (&node.as_call_arg(i) == arg) {
        return &node;
      }
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(node, [&](const AstNode& child) {
    hit = call_taking(child, arg);
    return hit != nullptr;
  });
  return hit;
}

// AST of formula body `src` (no leading '=') as entry accepts it, or nullptr
// with `*failure` set in `src`'s coordinates: the parse diagnostic, a
// qualified built-in, and with `refusals` a number past Excel's entry range (`1E+308`), a non-reference argument to a
// reference-only parameter (`SUBTOTAL(9,)`), an argument count the callee
// does not take (`ROWS()`), a newer error literal (`#CALC!`), a typed
// `ANCHORARRAY` call, an Excel 4.0 macro call (`GOTO(A1)`, `ABS?(1)`), a `:` endpoint that cannot be a reference
// (`A9:IFERROR(A2:A4,0)`), or a LET binding one name twice (`LET(x,1,x,2,x)`) or a LAMBDA declaring one twice.
// The grammar entry parses in: a cell formula's, or a defined-name body's.
using EntryParse = AstNode* (*)(std::string_view, Arena&, ParseFailure*);

// The first LET or LAMBDA under `node`, `node` included, that binds a name twice under defined-name identity (case
// beyond ASCII, width); nullptr when there is none.
const AstNode* find_name_bound_twice(const AstNode& node) {
  const bool let = node.kind() == parser::NodeKind::LetBinding;
  const std::uint32_t count = let                                       ? node.as_let_binding_count()
                              : node.kind() == parser::NodeKind::Lambda ? node.as_lambda_param_count()
                                                                        : 0U;
  const auto name = [&](std::uint32_t i) { return let ? node.as_let_binding_name(i) : node.as_lambda_param(i); };
  for (std::uint32_t i = 1; i < count; ++i) {
    for (std::uint32_t j = 0; j < i; ++j) {
      if (parser::same_param_name(name(j), name(i))) {
        return &node;
      }
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(node, [&](const AstNode& child) {
    hit = find_name_bound_twice(child);
    return hit != nullptr;
  });
  return hit;
}

// The first number under `node`, `node` included, whose leading digit lies above the decimal exponent Excel accepts
// on entry (9.99999999999999E+307 is the largest literal it takes); nullptr when there is none.
const AstNode* find_number_past_entry_range(const AstNode& node) {
  static const double kSmallestPast = [] {
    double floor = 0.0;
    parse_excel_decimal("1E308", &floor);
    return floor;
  }();
  if (node.kind() == parser::NodeKind::Literal && node.as_literal().is_number() &&
      std::fabs(node.as_literal().as_number()) >= kSmallestPast) {
    return &node;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(node, [&](const AstNode& child) {
    hit = find_number_past_entry_range(child);
    return hit != nullptr;
  });
  return hit;
}

// `root`, entry-parsed from `src`, or nullptr with `*failure` set when a refusal of `diagnose_entry` applies.
const AstNode* refuse_entry(const AstNode& root, std::string_view src, ParseFailure* failure) {
  ParseErrorCode code = ParseErrorCode::EntryReferenceRequired;
  const AstNode* call = nullptr;
  if ((call = find_number_past_entry_range(root)) != nullptr) {
    code = ParseErrorCode::LexerInvalidNumberLiteral;
  } else if ((call = find_qualified_builtin_call(root)) != nullptr) {
    code = ParseErrorCode::EntryQualifiedBuiltin;
  } else if (const AstNode* arg = find_non_reference_argument(root); arg != nullptr) {
    call = call_taking(root, arg);
  } else if ((call = find_wrong_arity_call(root)) != nullptr) {
    code = ParseErrorCode::EntryWrongArity;
  } else if ((call = find_refused_error_literal(root)) != nullptr) {
    code = ParseErrorCode::LexerInvalidErrorLiteral;
  } else if ((call = find_anchor_array_call(root)) != nullptr) {
    code = ParseErrorCode::EntryAnchorArrayCall;
  } else if ((call = find_refused_command_call(root)) != nullptr) {
    code = ParseErrorCode::EntryMacroCall;
  } else if ((call = find_uncallable_builtin_callee(root)) != nullptr) {
    code = ParseErrorCode::UnexpectedToken;
  } else if ((call = find_non_reference_range_endpoint(root)) != nullptr) {
    code = ParseErrorCode::InvalidRange;
  } else if ((call = find_overlong_external_sheet(root)) != nullptr) {
    code = ParseErrorCode::InvalidReference;
  } else if ((call = find_name_bound_twice(root)) != nullptr) {
    code = call->kind() == parser::NodeKind::Lambda ? ParseErrorCode::LambdaDuplicateParam
                                                    : ParseErrorCode::LetInvalidName;
  } else {
    return &root;
  }
  *failure = call != nullptr ? failure_at(code, call->range()) : whole_text_failure(code, src);
  return nullptr;
}

const AstNode* diagnose_entry(std::string_view src, Arena& arena, bool refusals, ParseFailure* failure,
                              EntryParse parse = &parse_formula_entry_with_diagnostics) {
  const AstNode* root = parse(src, arena, failure);
  if (root == nullptr || !refusals) {
    return root;
  }
  return refuse_entry(*root, src, failure);
}

// `failure`, from `diagnose_entry` on the body of `parsed` (the caller's
// `caller` after normalization), placed in `caller`: as is when `parsed` and
// `caller` agree up to its end, else as a re-diagnosis of `caller` finds it
// when that yields the same code, else over all of `caller`.
ParseFailure place_failure(std::string_view caller, std::string_view parsed, bool refusals, const ParseFailure& failure,
                           EntryParse parse = &parse_formula_entry_with_diagnostics) {
  const ParseFailure at = shift_parse_failure(failure, prefix_units(parsed, strip_formula_prefix(parsed)));
  const std::size_t bytes = utf16_to_byte_offset(parsed, at.range.end);
  if (caller.substr(0, bytes) == parsed.substr(0, bytes)) {
    return at;
  }
  const std::string_view body = strip_formula_prefix(caller);
  Arena arena;
  ParseFailure again;
  if (diagnose_entry(body, arena, refusals, &again, parse) == nullptr && again.code == failure.code) {
    return shift_parse_failure(again, prefix_units(caller, body));
  }
  return whole_text_failure(failure.code, caller);
}

// The range in `body` of `name` as `node` spells it: past the `(` of the node's parentheses, past the last `!` of a
// qualifier when `qualified`, and past the spaces after them, with the line and column of its start.
parser::TextRange own_name_range(std::string_view body, const AstNode& node, std::string_view name, bool qualified) {
  const std::size_t from = utf16_to_byte_offset(body, node.range().start);
  const std::string_view span = body.substr(from, utf16_to_byte_offset(body, node.range().end) - from);
  std::size_t at = 0;
  for (std::uint32_t open = 0; open < node.paren_depth() && at < span.size(); ++at) {
    if (span[at] == '(') {
      ++open;
    }
  }
  if (qualified) {
    const std::size_t bang = span.rfind('!');
    at = bang == std::string_view::npos ? at : bang + 1U;
  }
  while (at < span.size() && strings::is_ascii_space(span[at])) {
    ++at;
  }
  parser::TextRange range = formula_text_range(body, from + at, from + at);
  range.end = range.start + utf16_units_in(name);
  return range;
}

// The entry parse of typed `formula`'s body, or nullptr when it does not parse.
const AstNode* parse_typed(std::string_view formula, Arena& arena) {
  ParseFailure ignored;
  return parse_formula_entry_with_diagnostics(strip_formula_prefix(formula), arena, &ignored);
}

// The refusal of a leading byte-order mark or a second leading '=', which
// precede any parse.
std::optional<ParseFailure> refused_entry_prefix(std::string_view formula) {
  if (strings::starts_with(formula, "\xEF\xBB\xBF")) {
    return failure_at(ParseErrorCode::EntryBomNotSupported, parser::TextRange{0U, 1U, 1U, 1U});
  }
  if (strings::starts_with(formula, "==")) {
    return failure_at(ParseErrorCode::EntryDoubleEquals, parser::TextRange{1U, 2U, 1U, 2U});
  }
  return std::nullopt;
}

// The refusal of typed `formula` text, a table reference whose table name opens with an R1C1
// reference spelled in the profile locale of `book` and that names a table of `book`: Excel reads
// the typed `F[` as a row reference. Run on the text as typed, before structured references are
// bound, so a bare `[@Col]` has no such token and text naming no table falls through to R1C1.
// `root` is the entry parse of the body, or nullptr when it does not parse.
std::optional<ParseFailure> refused_typed_table_reference(std::string_view formula, const AstNode* root,
                                                          const Workbook& book) {
  const LocaleFacts& locale = locale_facts(book.excel_profile());
  const std::string_view body = strip_formula_prefix(formula);
  const AstNode* ref = root != nullptr ? find_refused_table_reference(
                                             *root, locale.r1c1_row, locale.r1c1_col,
                                             [](const void* ctx, std::string_view name) {
                                               return static_cast<const Workbook*>(ctx)->is_table_name(name);
                                             },
                                             &book)
                                       : nullptr;
  if (ref == nullptr) {
    return std::nullopt;
  }
  return shift_parse_failure(
      failure_at(ParseErrorCode::InvalidReference, own_name_range(body, *ref, ref->as_structured_ref_table(), false)),
      prefix_units(formula, body));
}

// The refusal of typed cell `formula` text holding a name that opens with an
// R1C1 reference of `book`'s locale and goes on past it, over the name itself.
// `root` as `refused_typed_table_reference`.
std::optional<ParseFailure> refused_typed_r1c1_name(std::string_view formula, const AstNode* root,
                                                    const Workbook& book) {
  const LocaleFacts& locale = locale_facts(book.excel_profile());
  const AstNode* node = root != nullptr ? find_refused_r1c1_name(*root, locale.r1c1_row, locale.r1c1_col) : nullptr;
  if (node == nullptr) {
    return std::nullopt;
  }
  const std::string_view name = node->kind() == parser::NodeKind::Call      ? node->as_call_name()
                                : node->kind() == parser::NodeKind::NameRef ? node->as_name()
                                                                            : node->as_external_ref_name();
  const std::string_view body = strip_formula_prefix(formula);
  return shift_parse_failure(failure_at(ParseErrorCode::InvalidReference,
                                        own_name_range(body, *node, name, node->kind() != parser::NodeKind::Call)),
                             prefix_units(formula, body));
}

// The refusal of typed `formula` text naming a chartsheet of `book` as the
// sheet of a cell reference: Excel stores no formula that reads one. `root` as
// `refused_typed_table_reference`.
std::optional<ParseFailure> refused_chartsheet_reference(std::string_view formula, const AstNode* root,
                                                         const Workbook& book) {
  const std::string_view body = strip_formula_prefix(formula);
  const AstNode* ref = root != nullptr
                           ? find_reference_to_sheet(
                                 *root,
                                 [](const void* ctx, std::string_view sheet) {
                                   const Sheet* found = static_cast<const Workbook*>(ctx)->sheet_by_name(sheet);
                                   return found != nullptr && found->kind() == SheetKind::kChartsheet;
                                 },
                                 &book)
                           : nullptr;
  if (ref == nullptr) {
    return std::nullopt;
  }
  return shift_parse_failure(failure_at(ParseErrorCode::InvalidReference, ref->range()), prefix_units(formula, body));
}

// The refusal of typed `formula` text whose local sheet qualifier names no
// sheet of `book` and holds `?` or `*`, which no sheet name can: Excel refuses
// the entry. A path qualifier (`\`, `/`, `[`) is not a local sheet and passes.
std::optional<ParseFailure> refused_wildcard_sheet_reference(std::string_view formula, const AstNode* root,
                                                             const Workbook& book) {
  const std::string_view body = strip_formula_prefix(formula);
  const AstNode* ref = root != nullptr
                           ? find_reference_to_sheet(
                                 *root,
                                 [](const void* ctx, std::string_view sheet) {
                                   return sheet.find_first_of("?*") != std::string_view::npos &&
                                          sheet.find_first_of("[\\/") == std::string_view::npos &&
                                          static_cast<const Workbook*>(ctx)->sheet_by_name(sheet) == nullptr;
                                 },
                                 &book)
                           : nullptr;
  if (ref == nullptr) {
    return std::nullopt;
  }
  return shift_parse_failure(failure_at(ParseErrorCode::InvalidReference, ref->range()), prefix_units(formula, body));
}

// The refusal of typed `formula` text using a built-in's name as a `:` endpoint
// or as a parenthesised callee (`(SUM)(1)`) that no binding or defined name
// visible from `sheet` (`Workbook::kNoSheet` outside a cell: workbook scope)
// takes. `root` as `refused_typed_table_reference`.
std::optional<ParseFailure> refused_builtin_name(std::string_view formula, const AstNode* root, const Workbook& book,
                                                 std::size_t sheet) {
  if (root == nullptr) {
    return std::nullopt;
  }
  struct Visible {
    const Workbook* book;
    std::int32_t local;
  };
  const Visible visible{&book, sheet == Workbook::kNoSheet ? -1 : static_cast<std::int32_t>(sheet)};
  const NameDefined defined = [](const void* ctx, std::string_view name) {
    const auto& v = *static_cast<const Visible*>(ctx);
    return scoped_name(*v.book, name, v.local, false) != nullptr ||
           (v.local >= 0 && scoped_name(*v.book, name, -1, false) != nullptr);
  };
  ParseErrorCode code = ParseErrorCode::InvalidRange;
  const AstNode* name = find_builtin_name_range_endpoint(*root, defined, &visible);
  if (name == nullptr && (name = find_builtin_name_callee(*root, defined, &visible)) != nullptr) {
    code = ParseErrorCode::UnexpectedToken;
  }
  if (name == nullptr) {
    return std::nullopt;
  }
  const std::string_view body = strip_formula_prefix(formula);
  return shift_parse_failure(failure_at(code, name->range()), prefix_units(formula, body));
}

// Whether `node` holds a one-column data or this-row reference, `T[x]` or `T[@x]`, to a table of
// `book` that has no column `x`: Excel does not store such a formula.
bool names_absent_table_column(const AstNode& node, const Workbook& book) {
  if (node.kind() == parser::NodeKind::StructuredRef) {
    const std::size_t table = sheet_names::resolve_table(book.tables(), node.as_structured_ref_table());
    if (table == sheet_names::kNotFound) {
      return false;
    }
    const std::optional<parser::StructuredRefPayload> payload =
        parser::parse_structured_ref_payload_text(node.as_structured_ref_column());
    return payload.has_value() && payload->columns.size() == 1U &&
           (payload->specifiers == 0U || payload->specifiers == parser::StructuredRefSpecifiers::kThisRow) &&
           sheet_names::resolve_named(book.tables()[table].columns, payload->columns.front()) == sheet_names::kNotFound;
  }
  return parser::any_child_node(node, [&](const AstNode& child) { return names_absent_table_column(child, book); });
}

// The first refusal of typed `formula` by prefix, typed table reference,
// chartsheet reference or wildcard sheet qualifier, in that order. Past the
// prefix, the body's entry parse goes to `*typed` (`formula` as its text) for
// a later stage to reuse.
std::optional<ParseFailure> refused_entry_text(std::string_view formula, const Workbook& book,
                                               PreparedFormula* typed = nullptr) {
  if (std::optional<ParseFailure> refused = refused_entry_prefix(formula)) {
    return refused;
  }
  PreparedFormula local;
  PreparedFormula& parsed = typed != nullptr ? *typed : local;
  parsed = PreparedFormula(std::string(formula));
  parsed.root = parse_typed(parsed.text, parsed.arena);
  if (std::optional<ParseFailure> refused = refused_typed_table_reference(formula, parsed.root, book)) {
    return refused;
  }
  if (std::optional<ParseFailure> refused = refused_chartsheet_reference(formula, parsed.root, book)) {
    return refused;
  }
  return refused_wildcard_sheet_reference(formula, parsed.root, book);
}

// The refusal of an `ANCHORARRAY` call in typed `formula`, in the coordinates
// of its body. Run on the text as typed: normalization respells the call as
// the `#` operator Excel accepts.
std::optional<ParseFailure> refused_anchor_array_call(std::string_view formula) {
  if (!strings::case_insensitive_contains(formula, parser::kAnchorArrayFn)) {
    return std::nullopt;
  }
  Arena arena;
  const AstNode* root = parse_typed(formula, arena);
  const AstNode* call = root != nullptr ? find_anchor_array_call(*root) : nullptr;
  if (call == nullptr) {
    return std::nullopt;
  }
  return failure_at(ParseErrorCode::EntryAnchorArrayCall, call->range());
}

// AST of entered `formula`'s stored spelling, both written to `*parsed`, or
// nullptr with `*failure` placed in `caller` (the text the caller passed,
// which `formula` binds): whitespace Excel refuses, or a stored spelling
// `diagnose_entry` refuses, or an `ANCHORARRAY` call as typed. A `typed`
// parse of the same body bytes is taken over instead of parsing again.
const AstNode* parse_entered_formula(std::string_view caller, std::string_view formula, PreparedFormula* parsed,
                                     ParseFailure* failure, EntryParse parse = &parse_formula_entry_with_diagnostics,
                                     PreparedFormula* typed = nullptr) {
  *parsed = PreparedFormula(Workbook::normalize_formula_text(std::string(formula), Workbook::FormulaSource::kEntered));
  const std::string* stored = &parsed->text;
  if (parser::has_refused_whitespace(formula, &is_builtin_function_name)) {
    *failure = whole_text_failure(ParseErrorCode::EntryRefusedWhitespace, caller);
    return nullptr;
  }
  if (const std::optional<ParseFailure> anchor = refused_anchor_array_call(formula); anchor.has_value()) {
    *failure = place_failure(caller, formula, /*refusals=*/true, *anchor, parse);
    return nullptr;
  }
  ParseFailure raw;
  const std::string_view body = strip_formula_prefix(*stored);
  const AstNode* root = nullptr;
  if (typed != nullptr && typed->root != nullptr && strip_formula_prefix(typed->text) == body) {
    parsed->arena = std::move(typed->arena);
    root = refuse_entry(*typed->root, body, &raw);
    typed->root = nullptr;
  } else {
    root = diagnose_entry(body, parsed->arena, /*refusals=*/true, &raw, parse);
  }
  parsed->root = root;
  if (root == nullptr) {
    *failure = place_failure(caller, *stored, /*refusals=*/true, raw, parse);
  }
  return root;
}

// The first LAMBDA under `node`, `node` included; nullptr when there is none.
const AstNode* find_lambda(const AstNode& node) {
  if (node.kind() == parser::NodeKind::Lambda) {
    return &node;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(node, [&](const AstNode& child) {
    hit = find_lambda(child);
    return hit != nullptr;
  });
  return hit;
}

// Entry of `formula` stored outside a cell, parsed by `parse`; with
// `refuse_lambda`, a LAMBDA anywhere in it is refused at its first one.
EntryResult enter_outside_cell(const Workbook& book, EnteredSpellings& spellings, std::string_view formula,
                               std::string* stored, ParseFailure* failure, EntryParse parse, bool refuse_lambda) {
  const ScopedEvalProfile profile_scope(book.excel_profile(), book.text_index_unit());
  if (!sheet_names::valid_utf8(formula)) {
    return EntryResult::kInvalidUtf8;
  }
  // The parser skips one '=' of its own, so a second one is refused here.
  PreparedFormula typed;
  if (const std::optional<ParseFailure> refused = refused_entry_text(formula, book, &typed)) {
    *failure = *refused;
    return EntryResult::kRefused;
  }
  if (const std::optional<ParseFailure> refused = refused_builtin_name(formula, typed.root, book, Workbook::kNoSheet)) {
    *failure = *refused;
    return EntryResult::kRefused;
  }
  if (has_entered_cell_shaped_param(formula)) {
    *failure = whole_text_failure(ParseErrorCode::EntryParamShapedName, formula);
    return EntryResult::kRefused;
  }
  const std::string bound = parser::bind_quoted_span_names(formula);
  PreparedFormula parsed;
  if (parse_entered_formula(formula, bound, &parsed, failure, parse) == nullptr) {
    return EntryResult::kRefused;
  }
  if (const AstNode* lambda = refuse_lambda && typed.root != nullptr ? find_lambda(*typed.root) : nullptr) {
    *failure = shift_parse_failure(failure_at(ParseErrorCode::EntryLambdaInRule, lambda->range()),
                                   prefix_units(formula, strip_formula_prefix(formula)));
    return EntryResult::kRefused;
  }
  *stored = parser::order_area_corners(spell_entered_names_in(book, spellings, Workbook::kNoSheet, parsed.text));
  return EntryResult::kStored;
}

}  // namespace

std::string_view EnteredSpellings::record(const void* self, std::string_view typed) {
  auto& spellings = static_cast<const EnteredSpellings*>(self)->spellings_;
  std::string key = sheet_names::wide_key(typed).value_or(std::string(typed));
  for (const auto& [seen_key, spelling] : spellings) {
    if (seen_key == key) {
      return spelling;
    }
  }
  spellings.emplace_back(std::move(key), std::string(typed));
  return spellings.back().second;
}

std::string_view EnteredSpellings::spelling(const Workbook& book, std::string_view typed) {
  if (!seeded_) {
    seeded_ = true;
    const ScopedEvalProfile profile_scope(book.excel_profile(), book.text_index_unit());
    const parser::EnteredNames names{&resolve_builtin_function_name, &no_entry_name, &record, this};
    for (const DefinedName& name : book.defined_names()) {
      (void)parser::spell_entered_names(name.formula, names);
    }
    for (std::size_t s = 0; s < book.sheet_count(); ++s) {
      const Sheet& sheet = book.sheet(s);
      std::vector<CellAddress> cells = sheet.all_formula_cells();
      sort_by_index(cells, [](const CellAddress& a, const CellAddress& b) {
        return a.row != b.row ? a.row < b.row : a.col < b.col;
      });
      for (const CellAddress& address : cells) {
        Sheet::CellRead read;
        sheet.read_formula_cell(address.row, address.col, read);
        (void)parser::spell_entered_names(read.formula_text(), names);
      }
    }
  }
  return record(this, typed);
}

std::string_view EnteredSpellings::adopt(const Workbook& book, std::string_view name) {
  (void)spelling(book, name);
  const std::string key = sheet_names::wide_key(name).value_or(std::string(name));
  for (auto& [seen_key, seen] : spellings_) {
    if (seen_key == key) {
      seen.assign(name.data(), name.size());
      return seen;
    }
  }
  return spelling(book, name);
}

EntryResult enter_cell_formula(const Workbook& book, EnteredSpellings& spellings, std::size_t sheet, std::uint32_t row,
                               std::uint32_t col, std::string_view formula, std::string* stored, ParseFailure* failure,
                               PreparedFormula* parsed) {
  // Built-in names are judged against the book's host.
  const ScopedEvalProfile profile_scope(book.excel_profile(), book.text_index_unit());
  if (!sheet_names::valid_utf8(formula)) {
    return EntryResult::kInvalidUtf8;
  }
  PreparedFormula typed;
  if (const std::optional<ParseFailure> refused = refused_entry_text(formula, book, &typed)) {
    *failure = *refused;
    return EntryResult::kRefused;
  }
  if (const std::optional<ParseFailure> refused = refused_typed_r1c1_name(formula, typed.root, book)) {
    *failure = *refused;
    return EntryResult::kRefused;
  }
  if (const std::optional<ParseFailure> refused = refused_builtin_name(formula, typed.root, book, sheet)) {
    *failure = *refused;
    return EntryResult::kRefused;
  }
  const std::string bound = parser::bind_quoted_span_names(book.bind_entered_structured_refs(formula, sheet, row, col));
  if (has_entered_cell_shaped_param(bound)) {
    *failure = whole_text_failure(ParseErrorCode::EntryParamShapedName, formula);
    return EntryResult::kRefused;
  }
  ParseFailure a1_failure;
  bool a1_failed = false;
  {
    PreparedFormula a1;
    const AstNode* root =
        parse_entered_formula(formula, bound, &a1, &a1_failure, &parse_formula_entry_with_diagnostics, &typed);
    if (root != nullptr && !needs_r1c1_entry(*root, bound, book)) {
      if (names_absent_table_column(*root, book)) {
        *failure = whole_text_failure(ParseErrorCode::StructuredRefInvalid, formula);
        return EntryResult::kRefused;
      }
      // An area token typed corner-reversed is stored top-left first.
      *stored = with_formula_prefix(parser::order_area_corners(spell_entered_names_in(book, spellings, sheet, bound)));
      if (parsed != nullptr) {
        *parsed = std::move(a1);
      }
      return EntryResult::kStored;
    }
    a1_failed = root == nullptr;
  }
  // Excel reads text that fails as A1 again as R1C1 relative to the cell.
  std::optional<std::string> translated = translate_r1c1_entry(bound, row, col);
  if (translated) {
    PreparedFormula r1c1;
    ParseFailure r1c1_failure;
    if (const AstNode* root = parse_entered_formula(*translated, *translated, &r1c1, &r1c1_failure); root != nullptr) {
      // The A1 reading shows no sheet reference in `Chart1!R1C1`, so what it refuses is checked again here.
      if (refused_chartsheet_reference(*translated, root, book) ||
          refused_wildcard_sheet_reference(*translated, root, book)) {
        *failure = whole_text_failure(ParseErrorCode::InvalidReference, formula);
        return EntryResult::kRefused;
      }
      if (names_absent_table_column(*root, book)) {
        *failure = whole_text_failure(ParseErrorCode::StructuredRefInvalid, formula);
        return EntryResult::kRefused;
      }
      *stored =
          with_formula_prefix(parser::order_area_corners(spell_entered_names_in(book, spellings, sheet, *translated)));
      if (parsed != nullptr) {
        *parsed = std::move(r1c1);
      }
      return EntryResult::kStored;
    }
  }
  // A failed A1 reading is the one the caller's text locates; text that read
  // as A1 failed only as the R1C1 reference it names.
  *failure = a1_failed ? a1_failure : whole_text_failure(ParseErrorCode::InvalidReference, formula);
  return EntryResult::kRefused;
}

EntryResult enter_stored_formula(const Workbook& book, EnteredSpellings& spellings, std::string_view formula,
                                 std::string* stored, ParseFailure* failure) {
  return enter_outside_cell(book, spellings, formula, stored, failure, &parse_formula_entry_with_diagnostics,
                            /*refuse_lambda=*/true);
}

EntryResult enter_name_body(const Workbook& book, EnteredSpellings& spellings, std::string_view formula,
                            std::string* stored, ParseFailure* failure) {
  return enter_outside_cell(book, spellings, formula, stored, failure, &parse_name_body_with_diagnostics,
                            /*refuse_lambda=*/false);
}

std::string spell_loaded_cell_formula(const Workbook& book, std::size_t sheet, const ExcelProfile& profile,
                                      const std::vector<LoadedNameFold>& folds, std::string_view formula) {
  const ScopedEvalProfile profile_scope(profile, book.text_index_unit());
  const EntrySpellingContext ctx{&book, nullptr, sheet, profile.locale, &folds};
  const parser::EnteredNames names{&resolve_builtin_function_name, &own_entry_name, &kept_unknown_name, &ctx};
  std::string spelled = parser::spell_entered_names(formula, names);
  if (spelled.find('!') == std::string::npos) {
    return spelled;
  }
  return order_loaded_qualifiers(book, spelled);
}

std::string order_loaded_sheet_spans(const Workbook& book, std::string_view formula) {
  // Both qualifier passes act only on a qualifier ending in `!`.
  if (formula.find('!') == std::string_view::npos) {
    return std::string(formula);
  }
  return parser::order_sheet_spans(formula, parser::SheetOrder{&entry_sheet_position, &book});
}

std::string order_loaded_qualifiers(const Workbook& book, std::string_view formula) {
  if (formula.find('!') == std::string_view::npos) {
    return std::string(formula);
  }
  const parser::SheetOrder order{&entry_sheet_position, &book};
  return parser::unquote_loaded_qualifiers(parser::order_sheet_spans(formula, order), order);
}

std::string spell_folded_names(const Workbook& book, const std::vector<DefinedName>& names, std::int32_t local_sheet_id,
                               const std::vector<LoadedNameFold>& folds, std::string_view formula) {
  const FoldedNameContext ctx{&book, &names, &folds, local_sheet_id};
  const parser::EnteredNames spelled{&no_builtin_function, &folded_entry_name, &kept_unknown_name, &ctx};
  return parser::spell_entered_names(formula, spelled);
}

const AstNode* parse_evaluated_formula(std::string_view formula, std::string_view bound, Arena& arena,
                                       ParseFailure* failure) {
  ParseFailure raw;
  const AstNode* root = diagnose_entry(strip_formula_prefix(bound), arena, /*refusals=*/false, &raw);
  if (root == nullptr) {
    *failure = place_failure(formula, bound, /*refusals=*/false, raw);
  }
  return root;
}

}  // namespace eval
}  // namespace formulon
