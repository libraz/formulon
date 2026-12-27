//
// Parser-level error model.
//
// `ParseErrorCode` consolidates lexer-level codes (promoted from
// `LexerErrorCode`) with the syntactic parser-level codes that the Pratt
// parser produces. Semantic failures (unknown function or name, arity
// mismatches, and workbook-dependent reference validation) belong to the
// evaluator / FunctionRegistry boundary rather than this syntax diagnostic
// catalogue.
//
// Messages are static English literals (one per code, no parameterisation).
// The `string_view` in `ParseError::message` therefore points at program-
// lifetime storage and the AST consumer can hold onto it freely. The
// `suggestion` slot is reserved for the upcoming Suggestion engine and is
// always left empty for now.

#ifndef FORMULON_PARSER_PARSE_ERROR_H_
#define FORMULON_PARSER_PARSE_ERROR_H_

#include <cstdint>
#include <string_view>

#include "parser/token.h"

namespace formulon {
namespace parser {

/// Error catalogue for the Pratt parser.
///
/// Codes 0..7 mirror `LexerErrorCode` so callers see a single enum after
/// promotion. Codes 8..28 are parser-level, 29..39 entry refusals. Numeric
/// values are stable and mirrored by the C ABI's `fm_parse_error_code_t`;
/// do not reorder, append-only. `parse_status.h` maps each to a status.
enum class ParseErrorCode : std::uint16_t {
  // Lexer-level (promoted from LexerErrorCode).
  LexerInvalidCharacter = 0,
  LexerUnterminatedString,
  LexerUnterminatedSheetQuote,
  LexerInvalidNumberLiteral,
  LexerInvalidErrorLiteral,
  LexerInvalidEscape,
  LexerInvalidReference,
  LexerExcessiveLength,
  // Parser-level: token-shape errors.
  UnexpectedToken,
  UnexpectedEof,
  ExpectedExpression,
  ExpectedCloseParen,          // `=(1+2`
  UnbalancedBraces,            // `={1,2`
  ArrayRowMismatch,            // `={1,2;3}`
  ExpectedRParenOrComma,       // arg list separator missing
  ExpectedCommaOrSemiInArray,  // `={1 2}`
  InvalidReference,            // structurally invalid ref / range endpoint
  UnsupportedConstruct,        // grammar form not yet implemented
  // Parser-level: panic-mode recovery and bracket-parity errors.
  ExpectedOpenParen,     // `=SUM 1,2)` (function name without `(`)
  ExpectedComma,         // `=SUM(1 2)`
  UnbalancedBrackets,    // `=Table[col`
  InvalidRange,          // `=A1:foo` (rhs of `:` not ref-like)
  NestedFormulaTooDeep,  // nesting past max_parse_depth or Excel's call / parenthesis limits
  TooManyErrors,         // accumulated error count hit the cap
  // Parser-level: LET-specific validation.
  LetInvalidName,  // LET binding name is empty, clashes with an A1 cell ref, fails the identifier syntax, or (at
                   // entry) repeats an earlier binding of the same LET
  LetWrongArity,   // LET argument count is even, or less than the required body-plus-one-binding minimum
  // Parser-level: LAMBDA-specific validation.
  LambdaInvalidParam,    // LAMBDA parameter slot is not a bare identifier, or has a cell-ref shape
  LambdaEmpty,           // LAMBDA was invoked with an empty argument list (the body is mandatory)
  LambdaDuplicateParam,  // Two LAMBDA parameters share the same name
  // Entry refusals: formulas that parse but that Excel refuses at entry, or that a saved file cannot hold.
  // Produced at the public formula-entry boundary, never by the Pratt parser.
  EntryWrongArity,         // `=ROWS()`: argument count the callee does not take
  EntryReferenceRequired,  // `=SUBTOTAL(9,1)`: reference-only parameter given a non-reference
  EntryQualifiedBuiltin,   // `=Sheet1!SUM(1)`: built-in qualified with a sheet or book
  EntryRefusedWhitespace,  // whitespace Excel refuses at entry
  EntryParamShapedName,    // `_xlpm.` typed before a cell-shaped name
  EntryDoubleEquals,       // `==1`
  EntryBomNotSupported,    // leading byte-order mark
  StructuredRefInvalid,    // malformed structured-reference payload
  EntryAnchorArrayCall,    // `=ANCHORARRAY(B1)`: the spill operator typed as a call
  EntryMacroCall,          // `=GOTO(A1)`, `=ABS?(1)`: a macro-only call or a dialog form
  EntryLambdaInRule,       // `=LAMBDA(r,r>0)(A2)` as a conditional-format or validation rule, or a CF threshold
};

/// Diagnostic severity. The parser currently emits only `Error`; `Warning`
/// is reserved for future use (e.g. style hints from the Suggestion engine).
enum class Severity : std::uint8_t { Error = 0, Warning = 1 };

/// A single parser error record.
///
/// `range` is in UTF-16 code units. These diagnostics are currently consumed
/// only by internal C++ callers; stable language bindings expose a failed
/// parse as their ordinary error status. `message` is a static English string
/// keyed off `code`; this will be swapped for an interned, parameterised
/// message once localisation lands.
///
/// `offending_token` is a span into the original source covering the token
/// that triggered the error (empty if not applicable). `suggestion` is
/// reserved for the upcoming Suggestion engine and is currently always
/// empty.
struct ParseError {
  ParseErrorCode code = ParseErrorCode::UnexpectedToken;
  TextRange range{};
  std::string_view message;
  std::string_view offending_token;
  Severity severity = Severity::Error;
  std::string_view suggestion;
};

/// Returns the canonical English message for `code`. The pointer references a
/// static string literal with program lifetime.
const char* default_message(ParseErrorCode code) noexcept;

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_PARSE_ERROR_H_
