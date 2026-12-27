//
// Built-in function name resolution over every source the engine
// recognises: the eager `FunctionRegistry`, the tree walker's lazy-dispatch
// table, and the parser-integrated special forms (LET / LAMBDA).
//
// Also owns the entry rule that follows from that set: Excel refuses a
// sheet- or book-qualified call to a built-in (`=Sheet1!SUM(1)`,
// `=Book!SUM(1)`) at entry, while the same spelling with a defined name
// (`=Sheet1!MyFn(1)`) or an unknown name (`=Sheet1!NOSUCH(1)`, `#NAME?`)
// is accepted. The parser cannot tell the two apart without the name set,
// so the rule runs here over the parsed tree.

#ifndef FORMULON_EVAL_BUILTIN_NAMES_H_
#define FORMULON_EVAL_BUILTIN_NAMES_H_

#include <cstdint>
#include <string_view>

#include "excel_profile.h"
#include "parser/ast.h"
#include "parser/parse_status.h"

namespace formulon {
class Arena;

namespace eval {

/// Most arguments a call may be written with, whatever the callee.
// @limit: excel
inline constexpr std::uint32_t kMaxCallArguments = 255U;

/// Returns the canonical UPPERCASE name of the built-in `name` refers to
/// (ASCII case-insensitive, no storage prefix), or nullptr when `name` is
/// not a built-in on `host` (a function the host lacks is an unknown name).
/// The returned pointer has program lifetime.
const char* resolve_builtin_function_name(std::string_view name, ExcelHost host);

/// `resolve_builtin_function_name` on the host of the open `ScopedEvalProfile`,
/// which the caller must have opened (entry opens the book's).
const char* resolve_builtin_function_name(std::string_view name);

/// Whether a call spelled `name`, storage prefix allowed, may call a LET,
/// LAMBDA or defined name: a built-in's spelling always calls the built-in.
/// Judged on the host of the open `ScopedEvalProfile`.
bool call_binds_name(std::string_view name);

/// The spelling formula entry gives a call of `name` on the host of the open
/// `ScopedEvalProfile`: the built-in's canonical name, or the name Excel
/// stores for a localised spelling the host also takes in invariant text
/// (`JIS` stores as `DBCS`); nullptr when `name` is not a built-in there.
const char* entered_builtin_spelling(std::string_view name);

/// Whether `name` is a built-in on every host. Stored text is read with this
/// host-free test: it refuses only what no host could have written, and a
/// bare call it accepts calls the built-in on any host that opens the file.
bool builtin_on_every_host(std::string_view name);

/// Stores the inclusive bounds of the written argument count Excel accepts
/// for the built-in `name` (ASCII case-insensitive, no storage prefix;
/// `kVariadic` for an open list) and returns true, or returns false when
/// `name` is not a built-in on `host`. Lazy forms are consulted first, as the
/// evaluator dispatches them first.
bool builtin_arity(std::string_view name, ExcelHost host, std::uint32_t* min_arity, std::uint32_t* max_arity);

/// `builtin_arity` on the host of the open `ScopedEvalProfile`.
bool builtin_arity(std::string_view name, std::uint32_t* min_arity, std::uint32_t* max_arity);

/// Returns the first callee in `root` that qualifies a built-in function
/// name with a sheet (`Sheet1!SUM`) or with the formula's own workbook
/// (`[0]!SUM`), or nullptr when there is none; a built-in on the host of the
/// open `ScopedEvalProfile`. A non-null result means Excel would reject the
/// formula at entry; its `range()` locates the offending callee.
const parser::AstNode* find_qualified_builtin_call(const parser::AstNode& root);

/// Returns the first argument in `root` that Excel refuses at entry because
/// the built-in's parameter takes only a reference (`SUMIF`'s range,
/// `SUBTOTAL`'s refs, `OFFSET`'s base, ...) and the argument is not a
/// reference expression: it is empty, a constant, an operator, or a call of a
/// built-in that never returns a reference. Reference expressions are cell,
/// range, 3-D, external and structured references, names, `#REF!`, spill
/// references, the range operators over references, `@` over one, lambda
/// calls, unknown functions, and calls of the built-ins that may return a
/// reference (`INDEX`, `INDIRECT`, `OFFSET`, `IF`, `CHOOSE`, `XLOOKUP`, `IFS`,
/// `SWITCH`, `LET`, `TRIMRANGE`, `SINGLE`, `TAKE`, `DROP`) whatever their
/// arguments. nullptr when there is none.
const parser::AstNode* find_non_reference_argument(const parser::AstNode& root);

/// Returns the first `:` endpoint in `root` that cannot stand for a reference
/// in the sense of `find_non_reference_argument` (`A9:IFERROR(A2:A4,0)`,
/// `SORT(A2:A4):A9`), which Excel refuses when typed. nullptr when there is
/// none. Meaningful for entered text only: a file keeps such a range, which
/// evaluates to #VALUE!.
const parser::AstNode* find_non_reference_range_endpoint(const parser::AstNode& root);

/// Whether the defined name `name` is visible to the text being entered.
using NameDefined = bool (*)(const void* ctx, std::string_view name);

/// Returns the first `:` endpoint in `root` that is an unqualified name
/// spelling a built-in function of the open profile's host (`A1:ABS`,
/// `LET(LE,5,LE:NA)`) and that neither a LET / LAMBDA binding nor a visible
/// defined name (`defined`) takes; Excel refuses such text when typed.
/// nullptr when there is none. Meaningful for entered text only: a file keeps
/// such a range, whose name evaluates to #NAME?.
const parser::AstNode* find_builtin_name_range_endpoint(const parser::AstNode& root, NameDefined defined,
                                                        const void* ctx);

/// Returns the first value call's callee in `root` that is a parenthesised,
/// unqualified name spelling a built-in function of the open profile's host
/// (`(SUM)(1)`) and that neither a LET / LAMBDA binding nor a visible defined
/// name (`defined`) takes; Excel refuses such text when typed. nullptr when
/// there is none. Meaningful for entered text only: a file keeps such a call.
const parser::AstNode* find_builtin_name_callee(const parser::AstNode& root, NameDefined defined, const void* ctx);

/// Returns the first call in `root` that Excel refuses at entry for its
/// argument count: more than 255 arguments for any callee, or, for a
/// built-in, a count outside its arity or one that breaks its argument
/// pairs (`COUNTIFS` takes range/criteria pairs, `SUMIFS` a range then
/// pairs). An omitted argument counts as written. nullptr when there is
/// none.
const parser::AstNode* find_wrong_arity_call(const parser::AstNode& root);

/// Returns the first error literal in `root` that Excel refuses when typed
/// (`#CALC!`, `#SPILL!`, `#FIELD!`, `#BLOCKED!`, `#CONNECT!`, `#BUSY!`,
/// `#UNKNOWN!`), wherever it sits in the formula. nullptr when there is none.
/// Meaningful for entered text only: files and cached values carry these
/// codes legitimately.
const parser::AstNode* find_refused_error_literal(const parser::AstNode& root);

/// Returns the first call to `ANCHORARRAY` in `root`, with or without its
/// `_xlfn.` prefix: Excel stores the `#` spill operator as that call but
/// refuses it when typed. nullptr when there is none.
const parser::AstNode* find_anchor_array_call(const parser::AstNode& root);

/// Returns the first call in `root` that Excel refuses at entry as an Excel 4.0
/// macro call: a call of a command or a macro-only function (`GOTO(A1)`,
/// `OPEN("x")`), or the dialog form of a built-in, an Ftab row or a macro-only
/// command (`ABS?(1)`, `OPEN?()`), unless a LET name in scope shadows it.
/// nullptr when there is none. Meaningful for entered text only: a file keeps
/// such a call verbatim.
const parser::AstNode* find_refused_command_call(const parser::AstNode& root);

/// Whether the built-in `name` (ASCII case-insensitive, no storage prefix) can
/// return a reference, which is what lets Excel take its result as a callee
/// when typed (`INDEX(A1:A2,1)(1)`, `TAKE(A1:A2,1)(1)`).
bool builtin_returns_reference(std::string_view name);

/// The built-in number format id a call of the built-in `name` (ASCII
/// case-insensitive, no storage prefix) gives the General cell it is entered
/// into, as Excel does (`DATE` 14, `NOW` 22, `TIME` 18); 0 for none.
std::uint16_t builtin_entry_number_format(std::string_view name);

/// Whether a call of the built-in `name` (ASCII case-insensitive, no storage
/// prefix) passes the number format of its first formatted argument to the
/// General cell it is entered into (`SUM`, `ROUND`).
bool builtin_passes_entry_format(std::string_view name);

/// Returns the first call in `root` invoked as a callee (`SUM(1)(1)`) that
/// names a built-in of the open profile's host which cannot return a
/// reference; Excel refuses such text when typed. nullptr when there is none.
/// Meaningful for entered text only: a file keeps such a call verbatim.
const parser::AstNode* find_uncallable_builtin_callee(const parser::AstNode& root);

/// Returns the first reference into another workbook in `root` whose sheet,
/// or either end of whose sheet span, is longer than a sheet name may be,
/// which Excel refuses when typed. nullptr when there is none. Meaningful for
/// entered text only: files carry such names verbatim.
const parser::AstNode* find_overlong_external_sheet(const parser::AstNode& root);

/// Returns the first cell or spill reference in `root` qualified with a sheet
/// for which `refused(ctx, sheet)` holds. nullptr when there is none.
const parser::AstNode* find_reference_to_sheet(const parser::AstNode& root,
                                               bool (*refused)(const void* ctx, std::string_view sheet),
                                               const void* ctx);

/// Returns the first structured reference in `root` whose table name opens
/// with an R1C1 reference spelled with `row_letter` / `col_letter` (a
/// locale's R1C1 tokens) and for which `is_table(ctx, name)` holds, which
/// Excel refuses when typed under that locale. nullptr when there is none.
/// Meaningful for entered text only.
const parser::AstNode* find_refused_table_reference(const parser::AstNode& root, char row_letter, char col_letter,
                                                    bool (*is_table)(const void* ctx, std::string_view name),
                                                    const void* ctx);

/// Returns the first name or call in `root`, qualified or not, whose name opens
/// with an R1C1 reference spelled with `row_letter` / `col_letter` and goes on
/// past it (`R1X`, `Sheet1!R1C1X`, `C2H5(1)`; see `opens_with_r1c1_run`), which
/// Excel refuses when typed into an A1 cell formula. An unqualified name that a
/// LET or LAMBDA in scope binds is exempt. nullptr when there is none.
/// Meaningful for entered text only.
const parser::AstNode* find_refused_r1c1_name(const parser::AstNode& root, char row_letter, char col_letter);

/// Parses a formula body at a public formula-entry boundary. The parser
/// accepts qualified names syntactically because they may denote defined
/// names; a qualified call of a function every host provides is nevertheless
/// invalid and is treated like any other parse failure by evaluation and
/// indexing callers. A function some host lacks may be qualified, as that
/// host stores it; entry refuses it per host (`find_qualified_builtin_call`).
/// The returned AST is owned by `arena`, or nullptr when parsing fails or the
/// AST contains such a qualified call.
parser::AstNode* parse_formula_entry(std::string_view src, Arena& arena);

/// `parse_formula_entry` that reports why it failed: the parse diagnostic, or
/// `EntryQualifiedBuiltin` over the offending callee. Returns the root
/// exactly when `parse_formula_entry` would. `out` must not be null and is
/// left untouched on success.
parser::AstNode* parse_formula_entry_with_diagnostics(std::string_view src, Arena& arena, parser::ParseFailure* out);

/// `parse_formula_entry` for a defined-name body, where a top-level comma is
/// the reference union operator (`Sheet1!$A$1,Sheet1!$B$1`).
parser::AstNode* parse_name_body(std::string_view src, Arena& arena);

/// `parse_formula_entry_with_diagnostics` for a defined-name body.
parser::AstNode* parse_name_body_with_diagnostics(std::string_view src, Arena& arena, parser::ParseFailure* out);

}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_BUILTIN_NAMES_H_
