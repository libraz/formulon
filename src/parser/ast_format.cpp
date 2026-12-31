//
// Excel-compatible AST → formula text formatter. The formatter mirrors the
// Pratt parser's recursive structure: each kind emits its surface form and
// recurses into children, attaching parentheses whenever the child's
// effective binding power is below the parent slot's minimum. The output
// re-parses to a structurally equivalent AST (verified by the round-trip
// tests in `tests/unit/parser/ast_format_test.cpp`).

#include "parser/ast_format.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "parser/ast.h"
#include "parser/ast_format_internal.h"
#include "parser/formula_prefix.h"
#include "parser/literal_spelling.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/structured_ref_payload.h"
#include "utils/double_format.h"
#include "utils/expected.h"  // FM_CHECK
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace parser {
namespace {

using detail::AppendBindingName;
using detail::AppendCellShapedCallName;
using detail::AppendLambdaParams;
using detail::AppendNameRef;
using detail::AppendParamName;
using detail::EmitCommaList;
using detail::HasParamPrefix;
using detail::kBpAtPrefix;
using detail::kBpIntersect;
using detail::kBpPostfixHash;
using detail::kBpPostfixPercent;
using detail::kBpRange;
using detail::kBpUnaryPrefix;
using detail::NameScope;
using detail::ParenCount;
using detail::PrintsSpliced;

// What the canonical formatter prints around each node besides its text.
struct Layout {
  ParenCounts parens;
  const FormulaWhitespace* whitespace = nullptr;
  NameScope* scope = nullptr;
};

// Appends the whitespace runs kept at `slot` / `index` of `node`, if any.
void AppendWhitespace(const Layout& layout, const AstNode& node, WhitespaceSlot slot, std::uint16_t index,
                      std::string& out) {
  if (layout.whitespace == nullptr) {
    return;
  }
  for (const WhitespaceRun& run : *layout.whitespace) {
    if (run.node == &node && run.slot == slot && run.index == index) {
      out.append(run.count, run.ch);
    }
  }
}

// Forward declaration: the full recursion target, which prints `node`
// inside the parentheses `layout` gives it.
void FormatNode(const AstNode& node, std::string& out, const Layout& layout);
// `FormatNode` without the node's own parentheses.
void FormatBare(const AstNode& node, std::string& out, const Layout& layout);

// Renders a Number payload. Outside an array constant a negative value is
// parenthesised so its leading `-` cannot glue onto an adjacent operator;
// `parenthesise_negative` turns that off for slots where Excel's grammar
// forbids parentheses.
//
// The parser writes a negative numeric as a unary minus over a positive
// literal everywhere except inside an array constant, where the sign is
// folded into the element value.
void FormatNumberLiteral(const Value& v, std::string& out, bool parenthesise_negative) {
  const double n = v.as_number();
  if (n < 0.0 && parenthesise_negative) {
    out.push_back('(');
    format_formula_number(out, n);
    out.push_back(')');
    return;
  }
  format_formula_number(out, n);
}

void FormatTextLiteral(std::string_view s, std::string& out) {
  // Excel string literals double embedded `"`; that is the only escape.
  out.push_back('"');
  for (char c : s) {
    if (c == '"') {
      out.push_back('"');
    }
    out.push_back(c);
  }
  out.push_back('"');
}

void FormatLiteral(const Value& v, std::string& out, bool parenthesise_negative = true) {
  switch (v.kind()) {
    case ValueKind::Blank:
      // A Blank literal represents an omitted argument. Its surrounding
      // call/array formatter emits the separators, which preserves the empty
      // slot (for example, FN(a,,b)). Rendering it as "" changes semantics:
      // many Excel functions distinguish an omitted argument from empty text.
      return;
    case ValueKind::Number:
      FormatNumberLiteral(v, out, parenthesise_negative);
      return;
    case ValueKind::Bool:
      out.append(v.as_boolean() ? "TRUE" : "FALSE");
      return;
    case ValueKind::Text:
      FormatTextLiteral(v.as_text(), out);
      return;
    case ValueKind::Error:
      out.append(display_name(v.as_error()));
      return;
    case ValueKind::Picture:
      // A picture is never a formula literal; it prints as the error it saves as.
      out.append(display_name(ErrorCode::Value));
      return;
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
      // The parser does not emit non-scalar Value literals; defensively
      // render an Excel-side `#VALUE!` so an exotic input still produces
      // parseable text rather than truncating the formula.
      out.append(display_name(ErrorCode::Value));
      return;
  }
}

// Appends the sheet-less cell part of a reference tail in A1 notation: a
// cell, a rectangle, or a whole column / row span (`A:C`, never `A:A:C:C`).
void AppendSheetlessArea(const Reference& first, const Reference& last, bool is_range, std::string& out) {
  const Reference first_ref = without_sheet(first);
  const std::size_t first_start = out.size();
  append_a1(first_ref, out);
  if (!is_range) {
    return;
  }
  const Reference end_ref = without_sheet(last);
  const bool axis_span =
      (first_ref.is_full_col && end_ref.is_full_col) || (first_ref.is_full_row && end_ref.is_full_row);
  if (axis_span) {
    out.resize(out.find(':', first_start));
  }
  out.push_back(':');
  const std::size_t end_start = out.size();
  append_a1(end_ref, out);
  if (axis_span) {
    out.resize(out.find(':', end_start));
  }
}

void AppendExternalQualifierParts(std::string_view path, std::string_view book, std::string_view sheet,
                                  std::string_view sheet_end, bool r1c1, const ExternalBookIndexer* indexer,
                                  std::string& out);

// A `#REF!` with its collapse site: `Sheet3!#REF!` in both forms, an external one through its book (the link index
// in storage); a dead sheet's `#REF!A1` in the formula bar, bare `#REF!` in storage.
void FormatErrorLiteral(const AstNode& node, bool storage, std::string& out,
                        const ExternalBookIndexer* indexer = nullptr) {
  const RefErrorSite* site = node.as_ref_error_site();
  if (site != nullptr && site->form == RefErrorSite::Form::kQualified) {
    append_sheet_name(site->sheet, site->sheet_quoted, out);
    out.push_back('!');
  } else if (site != nullptr && site->form == RefErrorSite::Form::kExternal) {
    const bool by_name = indexer != nullptr && indexer->ref_errors_by_name;
    if (by_name && site->path.empty() && site->sheet_end.empty() && site->book == site->sheet) {
      append_sheet_name(site->sheet, /*force_quote=*/false, out);
      out.push_back('!');
    } else {
      // The folder of a site written by name is the one the link's book path resolves to, when it states one.
      std::string folder;
      if (by_name && !site->path.empty() && indexer->book_path != nullptr) {
        const std::string full = indexer->book_path(indexer->book_path_ctx, site->path, site->book);
        folder = full.substr(0, full.find_last_of("/\\") + 1U);
      }
      // unmeasured: any other empty-path site keeps the `[Book]Sheet!` spelling.
      AppendExternalQualifierParts(folder.empty() ? site->path : folder, site->book, site->sheet, site->sheet_end,
                                   /*r1c1=*/false, by_name ? nullptr : indexer, out);
    }
  }
  out.append(display_name(node.as_error_literal()));
  if (site == nullptr || site->form != RefErrorSite::Form::kDeadSheet || storage) {
    return;
  }
  if (!site->has_address) {
    out.append(display_name(ErrorCode::Ref));
    return;
  }
  AppendSheetlessArea(site->first, site->last, site->is_range, out);
}

bool IsDecimal(std::string_view text) noexcept {
  return !text.empty() && detail::IsAllAsciiDigits(text);
}

// The qualifier of a cross-workbook reference through its `!`. With an
// `indexer` the book is the link index and the directory is dropped, the
// shape a stored formula carries.
void AppendExternalQualifierParts(std::string_view path, std::string_view book, std::string_view sheet,
                                  std::string_view sheet_end, bool r1c1, const ExternalBookIndexer* indexer,
                                  std::string& out) {
  std::string index_text;
  if (indexer != nullptr && indexer->sheet_position != nullptr && !sheet_end.empty()) {
    const std::size_t first = indexer->sheet_position(indexer->ctx, path, book, sheet);
    const std::size_t last = indexer->sheet_position(indexer->ctx, path, book, sheet_end);
    if (first != kUnknownSheet && last != kUnknownSheet && first > last) {
      std::swap(sheet, sheet_end);
    }
  }
  if (indexer != nullptr) {
    const std::uint32_t index = indexer->index(indexer->ctx, path, book);
    FM_CHECK(index != 0U, "cross-workbook reference names a book with no external link");
    index_text = std::to_string(index);
    book = index_text;
    path = {};
  }
  if (sheet.empty()) {
    // A book-scope name: `Book.xlsx!Name`, but `[1]!Name` for a book that
    // is a link index, which only the storage indexer and the XLSB decoder
    // produce, and `[Src2]!Name` for a book with no workbook extension.
    if (path.empty() && (IsDecimal(book) || !detail::HasWorkbookExtension(book))) {
      const bool quoted = !IsDecimal(book) && external_book_needs_quoting(book);
      out.append(quoted ? "'[" : "[");
      append_quote_escaped(book, out);
      out.append(quoted ? "]'!" : "]!");
      return;
    }
    if (path.empty() && !external_book_needs_quoting(book)) {
      out.append(book);
    } else {
      out.push_back('\'');
      append_quote_escaped(path, out);
      append_quote_escaped(book, out);
      out.push_back('\'');
    }
    out.push_back('!');
    return;
  }
  // An A1 span is quoted when either end would need quoting as a local sheet name, so `[1]Jan:Mar!` stays bare.
  const bool spans_sheets = !sheet_end.empty();
  const bool span_quoted =
      spans_sheets && !r1c1 && (local_sheet_needs_quoting_a1(sheet) || local_sheet_needs_quoting_a1(sheet_end));
  const bool quoted = !path.empty() || external_book_needs_quoting(book) || external_sheet_needs_quoting(sheet) ||
                      external_sheet_needs_quoting(sheet_end) || span_quoted;
  if (quoted) {
    out.push_back('\'');
  }
  append_quote_escaped(path, out);
  out.push_back('[');
  append_quote_escaped(book, out);
  out.push_back(']');
  append_quote_escaped(sheet, out);
  if (spans_sheets) {
    out.push_back(':');
    append_quote_escaped(sheet_end, out);
  }
  if (quoted) {
    out.push_back('\'');
  }
  out.push_back('!');
}

void AppendExternalQualifier(const AstNode& node, bool r1c1, const ExternalBookIndexer* indexer, std::string& out) {
  if (is_self_book_name_ref(node)) {
    out.append(detail::kSelfBookQualifier);
    return;
  }
  if (indexer != nullptr && indexer->names_by_path && indexer->book_path != nullptr &&
      is_book_scope_external_name(node)) {
    const std::string full =
        indexer->book_path(indexer->book_path_ctx, node.as_external_ref_path(), node.as_external_ref_book());
    if (!full.empty()) {
      append_sheet_name_quoted_if(full, true, out);
      out.push_back('!');
      return;
    }
  }
  AppendExternalQualifierParts(node.as_external_ref_path(), node.as_external_ref_book(), node.as_external_ref_sheet(),
                               node.as_external_ref_sheet_end(), r1c1, indexer, out);
}

// `storage` spells a table reference's payload in the long form Excel stores (`[#This Row],[v]` for `@v`).
void FormatExternalRef(const AstNode& node, std::string& out, const ExternalBookIndexer* indexer = nullptr,
                       bool storage = false) {
  const bool bare = storage && indexer != nullptr && indexer->bare_self_book != nullptr &&
                    is_self_book_name_ref(node) &&
                    indexer->bare_self_book(indexer->bare_ctx, node.as_external_ref_name());
  if (!bare) {
    AppendExternalQualifier(node, /*r1c1=*/false, indexer, out);
  }
  if (const std::string_view name = node.as_external_ref_name(); !name.empty()) {
    out.append(name);
    const std::string_view structured = node.as_external_ref_structured();
    const auto payload = storage && !structured.empty() ? parse_structured_ref_payload_text(structured) : std::nullopt;
    const std::string stored = payload ? stored_payload(*payload) : std::string(structured);
    detail::AppendStructuredPayload(node.as_external_ref_is_table(), stored, out);
    return;
  }
  AppendSheetlessArea(node.as_external_ref_cell(), node.as_external_ref_cell_end(), node.as_external_ref_is_range(),
                      out);
}

// A span whose first sheet is spelled like a LET / LAMBDA name in scope quotes too, since bare it reads as that name
// and `:`.
void FormatRef3D(const AstNode& node, const NameScope& scope, std::string& out) {
  // A 3-D range's sheet span (`SheetFrom:SheetTo`) quotes as a SINGLE
  // unit when either endpoint needs quoting -- `'Data:S2'!B1`, not
  // `Data:'S2'!B1` -- rather than quoting each sheet name independently.
  // Verified against a real Excel-365-produced package: a genuine 3-D
  // range from sheet `Data` to sheet `S2` (the latter ambiguous with a
  // cell reference) serialises as `SUM('Data:S2'!B1)`.
  const std::string_view begin = node.as_ref3d_sheet_begin();
  const std::string_view end = node.as_ref3d_sheet_end();
  detail::AppendSheetSpan(begin, end,
                          local_sheet_needs_quoting_a1(begin) || local_sheet_needs_quoting_a1(end) ||
                              detail::ContainsParamName(scope, begin),
                          out);
  out.push_back('!');
  AppendSheetlessArea(node.as_ref3d_cell(), node.as_ref3d_cell_end(), node.as_ref3d_is_range(), out);
}

void FormatStructuredRef(const AstNode& node, std::string& out) {
  out.append(node.as_structured_ref_table());
  // Two AST shapes need handling:
  //
  // 1. modifier == None: the parser packs the entire bracket payload into
  //    the `column` slot verbatim. We re-emit it inside a single bracket
  //    pair so the output round-trips through the parser ("Tbl[Region]",
  //    "Tbl[[#Headers],[Region]]", "Tbl[@Region]", ...).
  // 2. modifier != None: the factory was used directly with structured
  //    fields. Excel's surface form for "specifier + column" wraps each
  //    specifier in its own bracket pair and groups them inside an outer
  //    `[...]`: e.g. `Tbl[[#Data],[Region]]`. The bare-specifier shape is
  //    `Tbl[#Data]`. The `@` modifier is the lone exception: it sits
  //    directly before the column without an outer wrap (`Tbl[@Region]`).
  const std::string_view col = node.as_structured_ref_column();
  const StructuredRefModifier mod = node.as_structured_ref_modifier();
  if (mod == StructuredRefModifier::None) {
    out.push_back('[');
    out.append(col);
    out.push_back(']');
    return;
  }
  if (mod == StructuredRefModifier::At) {
    out.push_back('[');
    out.push_back('@');
    out.append(col);
    out.push_back(']');
    return;
  }
  std::string_view spec;
  switch (mod) {
    case StructuredRefModifier::Headers:
      spec = StructuredRefSpecifiers::kHeadersWord;
      break;
    case StructuredRefModifier::Data:
      spec = StructuredRefSpecifiers::kDataWord;
      break;
    case StructuredRefModifier::Totals:
      spec = StructuredRefSpecifiers::kTotalsWord;
      break;
    case StructuredRefModifier::All:
      spec = StructuredRefSpecifiers::kAllWord;
      break;
    case StructuredRefModifier::None:
    case StructuredRefModifier::At:
      // Handled above.
      return;
  }
  if (col.empty()) {
    out.push_back('[');
    out.append(spec);
    out.push_back(']');
    return;
  }
  out.append("[[");
  out.append(spec);
  out.append("],[");
  out.append(col);
  out.append("]]");
}

void FormatUnary(const AstNode& node, std::string& out, const Layout& layout) {
  const UnaryOp op = node.as_unary_op();
  if (op == UnaryOp::Percent) {
    FormatNode(node.as_unary_operand(), out, layout);
    AppendWhitespace(layout, node, WhitespaceSlot::kBeforeOperator, 0, out);
    out.push_back('%');
    return;
  }
  out.push_back(op == UnaryOp::Plus ? '+' : '-');
  FormatNode(node.as_unary_operand(), out, layout);
}

void FormatBinary(const AstNode& node, std::string& out, const Layout& layout) {
  FormatNode(node.as_binary_operand(0), out, layout);
  for (std::uint32_t i = 1; i < node.as_binary_arity(); ++i) {
    AppendWhitespace(layout, node, WhitespaceSlot::kBeforeOperator, static_cast<std::uint16_t>(i - 1U), out);
    out.append(binop_token(node.as_binary_op(i - 1U)));
    FormatNode(node.as_binary_operand(i), out, layout);
  }
}

// An unqualified name that the A1 text must quote; empty when it reads bare.
std::string_view A1QuotedName(std::string_view name) noexcept {
  return local_sheet_needs_quoting_a1(name) ? name : std::string_view{};
}

// Prints a `:` chain with `emit` printing each operand. The two halves of a
// whole-axis token print as one (`A:C`, each half cut at its own `:`);
// every other operand prints in full, so `H:H:E:E` keeps both of its
// tokens. Both A1 emitters share this so the spelling cannot drift
// between them. `storage` selects the stored text's quoting of a qualified
// right operand. Returns the offset of the last `:` written.
using OperandEmit = void (*)(const void* ctx, const AstNode& operand, std::string& out);
std::size_t EmitRangeChain(const AstNode& node, bool storage, std::string& out, OperandEmit emit, const void* ctx) {
  std::size_t last_colon = std::string::npos;
  const std::uint32_t n = node.as_range_arity();
  for (std::uint32_t i = 0; i < n; ++i) {
    if (i > 0U) {
      last_colon = out.size();
      out.push_back(':');
    }
    const AstNode& operand = node.as_range_operand(i);
    const bool spliced = (i > 0U && PrintsSpliced(node, i - 1U)) || (i + 1U < n && PrintsSpliced(node, i));
    const std::string quoted_unit = detail::RangeOperandQuotedUnit(node, i, A1QuotedName);
    const bool qualified_right = detail::QuotesQualifiedRightOperand(node, i, storage);
    if (spliced || !quoted_unit.empty() || qualified_right) {
      std::string text;
      emit(ctx, operand, text);
      if (qualified_right) {
        detail::QuoteLeadingQualifier(text);
      } else if (!quoted_unit.empty()) {
        detail::QuoteBareUnit(quoted_unit, text);
      }
      out.append(text, 0, spliced ? text.find(':') : std::string::npos);
    } else {
      emit(ctx, operand, out);
    }
  }
  return last_colon;
}

template <typename Emit>
std::size_t EmitRangeChain(const AstNode& node, bool storage, std::string& out, const Emit& emit) {
  return EmitRangeChain(
      node, storage, out,
      [](const void* ctx, const AstNode& operand, std::string& dst) { (*static_cast<const Emit*>(ctx))(operand, dst); },
      &emit);
}

void FormatRangeOp(const AstNode& node, std::string& out, const Layout& layout) {
  std::uint16_t position = 0;
  EmitRangeChain(node, /*storage=*/false, out, [&](const AstNode& operand, std::string& dst) {
    FormatNode(operand, dst, layout);
    AppendWhitespace(layout, node, WhitespaceSlot::kBeforeOperator, position++, dst);
  });
}

void FormatIntersect(const AstNode& node, std::string& out, const Layout& layout) {
  FormatNode(node.as_intersect_lhs(), out, layout);
  AppendWhitespace(layout, node, WhitespaceSlot::kBeforeOperator, 0, out);
  out.push_back(' ');
  FormatNode(node.as_intersect_rhs(), out, layout);
}

// Emits an array constant; `emit_element` writes one non-literal element. An
// Excel array constant admits only literal constants: no parentheses and no
// expressions. A negative literal therefore has to be written with a bare
// sign, or the emitted text is text Excel -- and this parser -- rejects.
using ElementEmit = void (*)(const void* ctx, const AstNode& element);
void EmitArrayConstant(const AstNode& node, std::string& out, ElementEmit emit_element, const void* ctx) {
  out.push_back('{');
  const std::uint32_t rows = node.as_array_rows();
  const std::uint32_t cols = node.as_array_cols();
  for (std::uint32_t r = 0; r < rows; ++r) {
    if (r > 0) {
      out.push_back(';');
    }
    EmitCommaList(cols, out, [&](std::uint32_t c) {
      const AstNode& element = node.as_array_element(r, c);
      if (element.kind() == NodeKind::Literal) {
        FormatLiteral(element.as_literal(), out, /*parenthesise_negative=*/false);
      } else {
        emit_element(ctx, element);
      }
    });
  }
  out.push_back('}');
}

template <typename EmitElement>
void EmitArrayConstant(const AstNode& node, std::string& out, const EmitElement& emit_element) {
  EmitArrayConstant(
      node, out, [](const void* ctx, const AstNode& element) { (*static_cast<const EmitElement*>(ctx))(element); },
      &emit_element);
}

void FormatUnion(const AstNode& node, std::string& out, const Layout& layout) {
  EmitCommaList(node.as_union_arity(), out, [&](std::uint32_t i) { FormatNode(node.as_union_child(i), out, layout); });
}

// Prints a `_TRO_*` call over a range as its operator (`A1:.A10`, `A.:A`) by
// respelling the range's own `:`; false, printing nothing, for any other
// argument or an argument whose operator spelling would not read back.
bool FormatTrimRef(const AstNode& node, TrimRefMode mode, std::string& out, const Layout& layout) {
  if (!trim_ref_operator_form(node)) {
    return false;
  }
  const AstNode& arg = node.as_call_arg(0);
  std::string text;
  std::size_t colon = std::string::npos;
  if (arg.kind() == NodeKind::ExternalRef) {
    // The area's `:` follows the last `!`; a workbook path may hold a `:` of its own.
    FormatExternalRef(arg, text);
    const std::size_t bang = text.rfind('!');
    colon = bang == std::string::npos ? std::string::npos : text.find(':', bang);
  } else if (arg.kind() == NodeKind::RangeOp && ParenCount(layout.parens, arg) == 0U) {
    // The operator respelled is the chain's last `:`.
    colon = EmitRangeChain(arg, /*storage=*/false, text,
                           [&](const AstNode& operand, std::string& dst) { FormatNode(operand, dst, layout); });
  } else if (arg.kind() == NodeKind::Ref && ParenCount(layout.parens, arg) == 0U) {
    // A whole column or row prints as one token; sheet names hold no `:`.
    FormatBare(arg, text, layout);
    colon = text.rfind(':');
  }
  if (colon == std::string::npos) {
    return false;
  }
  out.append(text, 0, colon);
  out.append(trim_ref_operator(mode));
  out.append(text, colon + 1, std::string::npos);
  return true;
}

void FormatCall(const AstNode& node, std::string& out, const Layout& layout) {
  if (const TrimRefMode mode = trim_ref_call_mode(node);
      mode != TrimRefMode::None && FormatTrimRef(node, mode, out, layout)) {
    return;
  }
  if (!AppendCellShapedCallName(node.as_call_name(), *layout.scope, out)) {
    out.append(node.as_call_name());
  }
  out.push_back('(');
  EmitCommaList(node.as_call_arity(), out, [&](std::uint32_t i) { FormatNode(node.as_call_arg(i), out, layout); });
  AppendWhitespace(layout, node, WhitespaceSlot::kBeforeClose, 0, out);
  out.push_back(')');
}

void FormatArrayLiteral(const AstNode& node, std::string& out, const Layout& layout) {
  EmitArrayConstant(node, out, [&](const AstNode& element) { FormatNode(element, out, layout); });
}

void FormatLambda(const AstNode& node, std::string& out, const Layout& layout) {
  detail::EmitLambda(
      node, /*storage=*/false, *layout.scope, out, [&] { out.append(kLambdaFn); },
      [&](const AstNode& child) { FormatNode(child, out, layout); });
}

void FormatLet(const AstNode& node, std::string& out, const Layout& layout) {
  detail::EmitLet(
      node, /*storage=*/false, *layout.scope, out, [&] { out.append(kLetFn); },
      [&](const AstNode& child) { FormatNode(child, out, layout); });
}

void FormatLambdaCall(const AstNode& node, std::string& out, const Layout& layout) {
  FormatNode(node.as_lambda_call_callee(), out, layout);
  out.push_back('(');
  EmitCommaList(node.as_lambda_call_arity(), out,
                [&](std::uint32_t i) { FormatNode(node.as_lambda_call_arg(i), out, layout); });
  out.push_back(')');
}

void FormatBare(const AstNode& node, std::string& out, const Layout& layout) {
  switch (node.kind()) {
    case NodeKind::Literal:
      FormatLiteral(node.as_literal(), out, /*parenthesise_negative=*/false);
      return;
    case NodeKind::Ref:
      append_a1(node.as_ref(), out);
      return;
    case NodeKind::SpillRef:
      if (const AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
        FormatNode(*anchor, out, layout);
      } else {
        append_a1(node.as_spill_ref(), out);
      }
      out.push_back('#');
      return;
    case NodeKind::Ref3D:
      FormatRef3D(node, *layout.scope, out);
      return;
    case NodeKind::ExternalRef:
      FormatExternalRef(node, out);
      return;
    case NodeKind::StructuredRef:
      FormatStructuredRef(node, out);
      return;
    case NodeKind::NameRef:
      AppendNameRef(node, *layout.scope, out);
      return;
    case NodeKind::UnaryOp:
      FormatUnary(node, out, layout);
      return;
    case NodeKind::BinaryOp:
      FormatBinary(node, out, layout);
      return;
    case NodeKind::RangeOp:
      FormatRangeOp(node, out, layout);
      return;
    case NodeKind::UnionOp:
      FormatUnion(node, out, layout);
      return;
    case NodeKind::IntersectOp:
      FormatIntersect(node, out, layout);
      return;
    case NodeKind::ImplicitIntersection:
      out.push_back('@');
      FormatNode(node.as_implicit_intersection_operand(), out, layout);
      return;
    case NodeKind::Call:
      FormatCall(node, out, layout);
      return;
    case NodeKind::ArrayLiteral:
      FormatArrayLiteral(node, out, layout);
      return;
    case NodeKind::Lambda:
      FormatLambda(node, out, layout);
      return;
    case NodeKind::LetBinding:
      FormatLet(node, out, layout);
      return;
    case NodeKind::LambdaCall:
      FormatLambdaCall(node, out, layout);
      return;
    case NodeKind::ErrorLiteral:
      FormatErrorLiteral(node, /*storage=*/false, out);
      return;
    case NodeKind::ErrorPlaceholder:
      // The placeholder represents a parse failure; rendering it as #REF!
      // keeps the round-trip from producing unparseable text. Real callers
      // should not be re-formatting trees that contain placeholders.
      out.append(display_name(ErrorCode::Ref));
      return;
  }
}

void FormatNode(const AstNode& node, std::string& out, const Layout& layout) {
  const std::uint16_t n = ParenCount(layout.parens, node);
  for (unsigned i = n; i >= 1U; --i) {
    AppendWhitespace(layout, node, WhitespaceSlot::kBeforeOpen, static_cast<std::uint16_t>(i), out);
    out.push_back('(');
  }
  AppendWhitespace(layout, node, WhitespaceSlot::kBeforeText, 0, out);
  FormatBare(node, out, layout);
  for (unsigned i = 1; i <= n; ++i) {
    AppendWhitespace(layout, node, WhitespaceSlot::kBeforeClose, static_cast<std::uint16_t>(i), out);
    out.push_back(')');
  }
}

// Storage-form emitter: mirrors `FormatNode`'s dispatch but spells each
// function name the way the file stores it (via the injected speller,
// which owns both the `_xlfn.` / `_xlfn._xlws.` prefixes and any
// name Excel accepts without storing) and applies the `_xlpm.` LET /
// LAMBDA parameter prefix (tracked through a lexical scope stack). Leaf /
// operator rendering reuses the same free helpers and precedence rules as
// the canonical formatter so the two stay in lockstep.
struct StorageEmitter {
  StorageFunctionNameSpeller spell;
  std::vector<std::string_view> scope;  // in-scope LET binding / LAMBDA param names
  const std::vector<const AstNode*>* omitted_at = nullptr;
  const ExternalBookIndexer* indexer = nullptr;
  const std::vector<const AstNode*>* function_values = nullptr;
  StorageBuiltinCallTest builtin_calls;
  ParenCounts parens;
  // The built-in named as a value call's callee being emitted (`(SUM)(1)`), stored `_xludf.` rather than `_xleta.`.
  const AstNode* udf_callee = nullptr;

  // A NameRef spelled in a different case than its binding is still that
  // parameter and must carry the `_xlpm.` prefix.
  bool in_scope(std::string_view name) const { return detail::ContainsParamName(scope, name); }

  void append_function_name(std::string& out, std::string_view canonical) const { out.append(spell(canonical)); }

  // True when the `@` at `node` is omitted from the written text.
  bool is_omitted(const AstNode& node) const {
    return omitted_at != nullptr && std::find(omitted_at->begin(), omitted_at->end(), &node) != omitted_at->end();
  }

  void emit(const AstNode& node, std::string& out) {
    // A `@` stored as a `SINGLE(...)` call needs no precedence parentheses, only those typed.
    const bool stored_as_call = node.kind() == NodeKind::ImplicitIntersection && !is_omitted(node);
    const std::uint16_t n = stored_as_call ? node.paren_depth() : ParenCount(parens, node);
    out.append(n, '(');
    emit_bare(node, out);
    out.append(n, ')');
  }

  void emit_bare(const AstNode& node, std::string& out) {
    switch (node.kind()) {
      case NodeKind::Literal:
        FormatLiteral(node.as_literal(), out, /*parenthesise_negative=*/false);
        return;
      case NodeKind::Ref:
        append_a1(node.as_ref(), out);
        return;
      case NodeKind::SpillRef: {
        // Excel's on-disk spelling of the postfix `#` operator is a call to
        // the internal `ANCHORARRAY` function (see
        // eval/dynamic_array/anchor.h), not the bare `<ref>#` the canonical
        // formatter uses. `append_function_name` supplies the `_xlfn.`
        // prefix the same way it does for any other future function.
        append_function_name(out, kAnchorArrayFn);
        out.push_back('(');
        if (const AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
          emit(*anchor, out);
        } else {
          append_a1(node.as_spill_ref(), out);
        }
        out.push_back(')');
        return;
      }
      case NodeKind::Ref3D:
        FormatRef3D(node, scope, out);
        return;
      case NodeKind::ExternalRef:
        FormatExternalRef(node, out, indexer, /*storage=*/true);
        return;
      case NodeKind::StructuredRef:
        FormatStructuredRef(node, out);
        return;
      case NodeKind::NameRef: {
        const std::string_view name = node.as_name();
        const std::string_view sheet = node.as_name_sheet();
        // A sheet-qualified name is a workbook name, never a LET / LAMBDA
        // parameter.
        const std::string_view bare = cell_shaped_name_bare(name);
        const bool param = sheet.empty() && in_scope(bare);
        if (param && !is_a1_cell_shaped(bare) && !HasParamPrefix(name)) {
          out.append(kParamPrefix);
        } else if (!param && function_values != nullptr &&
                   std::find(function_values->begin(), function_values->end(), &node) != function_values->end()) {
          // Excel upper-cases a built-in it stores as a value.
          out.append(&node == udf_callee ? kUdfPrefix : kEtaPrefix);
          out.append(strings::to_ascii_upper(name));
          return;
        }
        AppendNameRef(node, scope, out);
        return;
      }
      case NodeKind::UnaryOp:
        detail::EmitUnary(node, out, [&](const AstNode& child) { emit(child, out); });
        return;
      case NodeKind::BinaryOp:
        detail::EmitBinary(node, out, [&](const AstNode& child) { emit(child, out); });
        return;
      case NodeKind::RangeOp:
        EmitRangeChain(node, /*storage=*/true, out, [this, &node](const AstNode& operand, std::string& dst) {
          // A self-book name after the first operand keeps its `[0]!` (`Sheet1:[0]!nm`).
          if (&operand != &node.as_range_operand(0) && operand.kind() == NodeKind::ExternalRef &&
              operand.paren_depth() == 0U && is_self_book_name_ref(operand)) {
            FormatExternalRef(operand, dst, nullptr, /*storage=*/true);
            return;
          }
          emit(operand, dst);
        });
        return;
      case NodeKind::UnionOp:
        EmitCommaList(node.as_union_arity(), out, [&](std::uint32_t i) { emit(node.as_union_child(i), out); });
        return;
      case NodeKind::IntersectOp:
        detail::EmitIntersect(node, out, [&](const AstNode& child) { emit(child, out); });
        return;
      case NodeKind::ImplicitIntersection:
        if (is_omitted(node)) {
          emit(node.as_implicit_intersection_operand(), out);
          return;
        }
        // Excel stores a written `@` as a call to `_xlfn.SINGLE`.
        append_function_name(out, kSingleFn);
        out.push_back('(');
        emit(node.as_implicit_intersection_operand(), out);
        out.push_back(')');
        return;
      case NodeKind::Call:
        emit_call(node, out);
        return;
      case NodeKind::ArrayLiteral:
        emit_array(node, out);
        return;
      case NodeKind::Lambda:
        emit_lambda(node, out);
        return;
      case NodeKind::LetBinding:
        emit_let(node, out);
        return;
      case NodeKind::LambdaCall:
        emit_lambda_call(node, out);
        return;
      case NodeKind::ErrorLiteral:
        FormatErrorLiteral(node, /*storage=*/true, out, indexer);
        return;
      case NodeKind::ErrorPlaceholder:
        out.append(display_name(ErrorCode::Ref));
        return;
    }
  }

  void emit_call(const AstNode& node, std::string& out) {
    // `f(-2)` calls a LET / LAMBDA parameter.
    const std::string_view name = node.as_call_name();
    if (AppendCellShapedCallName(name, scope, out)) {
      // Spelled with its prefix already.
    } else if (in_scope(name) && !builtin_calls.binds(builtin_calls.host, name)) {
      AppendParamName(name, out);
    } else {
      append_function_name(out, name);
    }
    out.push_back('(');
    EmitCommaList(node.as_call_arity(), out, [&](std::uint32_t i) { emit(node.as_call_arg(i), out); });
    out.push_back(')');
  }

  void emit_array(const AstNode& node, std::string& out) {
    EmitArrayConstant(node, out, [&](const AstNode& element) { emit(element, out); });
  }

  void emit_lambda(const AstNode& node, std::string& out) {
    detail::EmitLambda(
        node, /*storage=*/true, scope, out, [&] { append_function_name(out, kLambdaFn); },
        [&](const AstNode& child) { emit(child, out); });
  }

  void emit_let(const AstNode& node, std::string& out) {
    detail::EmitLet(
        node, /*storage=*/true, scope, out, [&] { append_function_name(out, kLetFn); },
        [&](const AstNode& child) { emit(child, out); });
  }

  void emit_lambda_call(const AstNode& node, std::string& out) {
    udf_callee = &node.as_lambda_call_callee();
    emit(node.as_lambda_call_callee(), out);
    out.push_back('(');
    EmitCommaList(node.as_lambda_call_arity(), out, [&](std::uint32_t i) { emit(node.as_lambda_call_arg(i), out); });
    out.push_back(')');
  }
};

}  // namespace

namespace detail {

void AppendStructuredPayload(bool table, std::string_view structured, std::string& out) {
  if (table) {
    out.push_back('[');
    out.append(structured);
    out.push_back(']');
  }
}

}  // namespace detail

const char* binop_token(BinOp op) noexcept {
  switch (op) {
    case BinOp::Add:
      return "+";
    case BinOp::Sub:
      return "-";
    case BinOp::Mul:
      return "*";
    case BinOp::Div:
      return "/";
    case BinOp::Pow:
      return "^";
    case BinOp::Concat:
      return "&";
    case BinOp::Eq:
      return "=";
    case BinOp::NotEq:
      return "<>";
    case BinOp::Lt:
      return "<";
    case BinOp::LtEq:
      return "<=";
    case BinOp::Gt:
      return ">";
    case BinOp::GtEq:
      return ">=";
  }
  return "+";
}

void append_external_qualifier(const RefErrorSite& site, bool r1c1, std::string& out) {
  AppendExternalQualifierParts(site.path, site.book, site.sheet, site.sheet_end, r1c1, nullptr, out);
}

void append_external_qualifier(const AstNode& node, bool r1c1, std::string& out) {
  AppendExternalQualifier(node, r1c1, nullptr, out);
}

void collect_parenthesized_nodes(const AstNode& root, ParenCounts& out) {
  if (ast_depth_within_limit(root, kMaxFormulaAstDepth)) {
    detail::CollectRootParens(root, {}, out);
  }
}

const WhitespaceRun* find_whitespace(const FormulaWhitespace& whitespace, const AstNode& node, WhitespaceSlot slot,
                                     std::uint16_t index) {
  for (const WhitespaceRun& run : whitespace) {
    if (run.node == &node && run.slot == slot && run.index == index) {
      return &run;
    }
  }
  return nullptr;
}

std::string format_formula(const AstNode& node, const FormulaWhitespace* whitespace) {
  return format_formula_in_scope(node, {}, whitespace);
}

std::string format_formula_in_scope(const AstNode& node, const std::vector<std::string_view>& scope_names,
                                    const FormulaWhitespace* whitespace) {
  if (!ast_depth_within_limit(node, kMaxFormulaAstDepth)) {
    return std::string(display_name(ErrorCode::Ref));
  }
  NameScope scope;
  scope.reserve(scope_names.size());
  for (const std::string_view name : scope_names) {
    scope.push_back(cell_shaped_name_bare(name));
  }
  Layout layout;
  layout.whitespace = whitespace != nullptr && !whitespace->empty() ? whitespace : nullptr;
  layout.scope = &scope;
  detail::CollectRootParens(node, scope, layout.parens);
  std::string out;
  out.reserve(64);
  FormatNode(node, out, layout);
  return out;
}

std::string format_formula_storage(const AstNode& node, StorageFunctionNameSpeller spell,
                                   const StorageBuiltinCallTest& builtin_calls,
                                   const std::vector<const AstNode*>* omitted_at, const ExternalBookIndexer* indexer,
                                   const std::vector<const AstNode*>* function_values) {
  if (!ast_depth_within_limit(node, kMaxFormulaAstDepth)) {
    return std::string(display_name(ErrorCode::Ref));
  }
  StorageEmitter emitter{spell, {}, omitted_at, indexer, function_values, builtin_calls, {}};
  detail::CollectRootParens(node, {}, emitter.parens);
  std::string out;
  out.reserve(64);
  emitter.emit(node, out);
  return out;
}

}  // namespace parser
}  // namespace formulon
