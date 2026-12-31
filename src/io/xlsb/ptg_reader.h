//
// MS-XLSB Ptg stream -> parser AST decoder.
//
// The XLSB `CellParsedFormula` body (the `rgce` Ptg byte stream) is
// reverse-Polish: operand tokens push onto a stack, operator and
// function tokens pop their operands and push a result. This module
// runs that stack machine and rebuilds the same `parser::AstNode` tree
// the Pratt parser would produce for the equivalent A1 formula text, so
// the rest of the engine (formatter, evaluator) consumes a single AST
// representation regardless of the source container (xlsx text vs xlsb
// Ptg bytes).
//
// Coverage is the common token set that appears in the overwhelming
// majority of real formulas (see `decode_ptgs` doc for the full list).
// Tokens outside that set are surfaced as `kIoXlsbUnsupportedPtg` so the
// reader can fall back to preserving the cached value rather than
// inventing a wrong formula. Every byte read is bounds-checked against
// the record payload — this is binary parsing of untrusted input.
//
// Design references:
//   * [MS-XLSB] §2.5.97 (Ptg) and the per-Ptg sub-sections.

#ifndef FORMULON_IO_XLSB_PTG_READER_H_
#define FORMULON_IO_XLSB_PTG_READER_H_

#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <vector>

#include "io/xlsb/ptg.h"
#include "io/zip_reader.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/function_ref.h"

namespace formulon {
namespace io {
namespace xlsb {

/// One workbook-scope `BrtName` entry: a `<definedName>`-equivalent or a
/// hidden `_xlfn.*` / `_xlpm.*` future-function / LET-LAMBDA-parameter
/// placeholder. `PtgName`'s `ilbl` (1-based) indexes this table in
/// declaration order.
struct XlsbName {
  /// `-1` = workbook scope; otherwise the 0-based sheet index the name
  /// is local to.
  std::int32_t itab = -1;
  std::string name;
  /// `BrtName`'s `fHidden` bit. Set for the `_xlfn.*` / `_xlpm.*`
  /// future-function and LET/LAMBDA-parameter placeholders `PtgName`
  /// resolves internally; clear for genuine user-visible defined names
  /// that should also be registered on the workbook's defined-name
  /// table (see `RegisterDefinedNames`).
  bool hidden = false;
};

/// One `BrtExternSheet` entry: resolves a `PtgRef3d` / `PtgArea3d`
/// `ixti` (a direct 0-based index into this table) to the 0-based sheet
/// range it qualifies. `itab_first == itab_last` is an ordinary
/// single-sheet qualified reference (`Sheet2!A1`); `itab_first !=
/// itab_last` is a genuine 3-D range (`Sheet1:Sheet3!A1`).
struct XlsbSheetRange {
  std::int32_t itab_first = -1;
  std::int32_t itab_last = -1;
  /// Which book the sheet range belongs to, resolved from
  /// `BrtExternSheet`'s `iSupBook` through the supporting-book list.
  /// `0` is this workbook; `N >= 1` is the N-th *external* book in
  /// package order, matching the `[N]` prefix the equivalent xlsx
  /// formula text carries. An external book's sheet indices are
  /// unrelated to `sheet_names`, so `decode_ptgs` refuses to resolve
  /// such an entry rather than binding the reference to a
  /// same-numbered local sheet.
  ///
  /// The raw `iSupBook` is deliberately not retained: it cannot answer
  /// this question on its own, because a workbook with no internal
  /// qualified references carries no `BrtSupSelf` entry and index 0 is
  /// then an external book.
  std::uint32_t external_book = 0;
  /// The add-in name table for a `BrtSupAddin` XTI, kept separate from
  /// package external books. `external_book` stays the unresolved sentinel
  /// so no sheet reference binds to it. `PtgNameX` binds a name only through
  /// a `(-2, -2)` XTI. Retained tails keep the entry together with its name
  /// table.
  std::shared_ptr<const std::vector<std::string>> addin_names = nullptr;
};

/// The name tables of one supporting workbook, as a `PtgNameX` /
/// `PtgRef3d` into that workbook needs them.
///
/// Both are the *supporting* workbook's, not this one's: an external
/// `BrtExternSheet` entry's `itabFirst` indexes `sheet_names` here, and
/// `PtgNameX`'s 1-based `ilbl` indexes `names`.
struct XlsbExternalBook {
  std::vector<std::string> sheet_names;
  std::vector<std::string> names;
};

/// The supporting workbooks in `[N]` order: entry `i` is the book a
/// formula spells `[i + 1]`.
///
/// A book whose external link part could not be decoded contributes an
/// empty entry rather than being omitted, so the index keeps its
/// meaning; a reference into it fails to resolve a sheet or name and is
/// reported undecodable.
using XlsbExternalBooks = std::vector<XlsbExternalBook>;

/// Builds the operand node for a `PtgSxName` name index.
using SxNameOperandHook = FunctionRef<Expected<parser::AstNode*, Error>(std::uint32_t, Arena&)>;

/// Decodes the `rgce` Ptg byte stream `ptgs` into a `parser::AstNode`
/// tree allocated in `arena`. The returned node is the formula root
/// (the single value left on the operand stack after the RPN walk).
///
/// Supported tokens (status `Full` in `ptg.h`):
///   * Operands: PtgInt, PtgNum, PtgStr, PtgBool, PtgErr, PtgMissArg,
///     PtgArray (constant arrays).
///   * References: PtgRef, PtgArea, PtgRef3d, PtgArea3d and their
///     RefErr / AreaErr forms (decoded to `#REF!`).
///   * Operators: Add/Sub/Mul/Div/Power/Concat, the six comparisons,
///     Uplus/Uminus/Percent, Paren, Range(`:`), Union(`,`),
///     Isect(space).
///   * Functions: PtgFunc (fixed arity) and PtgFuncVar (variable arity)
///     resolved via `func_id_table`; PtgFuncVar with the `id == 255`
///     future-function sentinel resolves the callee from a preceding
///     `PtgName` operand instead (post-2007 functions such as XLOOKUP,
///     LET, TEXTJOIN, CONCAT, IFS, SEQUENCE store their name this way —
///     see `name_table`). A `PtgNameX` from a `BrtSupAddin` book is
///     supported only as the direct callee operand of that same token,
///     and only for a book-scope `(-2, -2)` XTI.
///   * PtgAttr sub-kinds that are structurally transparent (Space is
///     dropped, Sum collapses to a unary SUM call, If/Choose/Goto
///     control jumps are consumed without changing the operand stack).
///   * PtgName: resolved through `name_table` into a `NameRef` (ordinary
///     defined-name reference) unless the resolved name is consumed by
///     the future-function dispatch above.
///
/// `rgcb` is the `CellParsedFormula`'s extra-data area (the bytes after
/// `rgce`, i.e. `cb` + its payload in the caller's framing). `PtgArray`
/// stores a 15-byte placeholder in `rgce` (the 1-byte class-marked opcode
/// plus 14 reserved bytes, per [MS-XLSB] 2.5.97.23); the real dimensions
/// and element values live in `rgcb`, consumed in encounter order (each
/// `PtgArray` token advances an internal cursor into `rgcb` by exactly
/// its own array's worth of bytes). Pass an empty span when the caller
/// knows the formula carries no array constants.
///
/// `sheet_names` maps a 0-based sheet index to a display name.
///
/// `name_table` is the workbook's `BrtName` list in declaration order;
/// `PtgName`'s 1-based `ilbl` indexes it (`name_table[ilbl - 1]`). An
/// entry local to a sheet other than `host_itab` decodes to the
/// sheet-qualified `Sheet2!Local`, the only spelling that reaches it from
/// the formula's sheet. `host_itab` is the 0-based sheet of a cell formula,
/// or `-1` (the default) where no sheet scope applies, such as a
/// defined-name body.
///
/// `sheet_ranges` is the workbook's `BrtExternSheet` list; `PtgRef3d` /
/// `PtgArea3d`'s `ixti` directly indexes it (0-based) to resolve the
/// qualified sheet range. When `sheet_ranges` is empty (no
/// `BrtExternSheet` record — e.g. a workbook with no qualified
/// references at all) the decoder falls back to treating `ixti` as a
/// direct 0-based index into `sheet_names`, matching pre-ExternSheet-
/// aware behaviour. When an index is out of range for either table the
/// decoder emits `#REF!` for the reference (Excel's own behaviour for a
/// dangling sheet index) rather than failing the whole formula. An entry
/// with a non-zero `external_book` qualifies a sheet of another
/// workbook; the decoder reports `kIoXlsbUnsupportedPtg` for it so the
/// caller keeps Excel's cached value instead of silently rebinding the
/// reference to a same-numbered local sheet.
///
/// `base` is the cell `PtgRefN` / `PtgAreaN` offsets resolve against (see
/// `PtgBaseCell`): a relative axis stores its offset modulo the grid (2^20
/// rows, 2^14 columns) and resolves with the same wrap, keeping its
/// relative flag; an absolute axis stores the index itself. Without a base
/// those tokens are `kIoXlsbUnsupportedPtg`.
///
/// `whitespace`, when given, receives the formula text's whitespace that
/// `PtgAttrSpace` tokens record, for `parser::format_formula` to print.
/// An attr applies to the token after it (control attrs and memory tokens
/// in between are transparent). Before an operand token, spaces (type 0),
/// line feeds (type 1), or line feeds then spaces precede that operand's
/// text; before an operator token, the operator; before a `PtgUminus` or
/// `PtgUplus`, spaces (type 0) or line feeds (type 1) precede the sign. Before a `PtgParen` or a
/// call token, spaces (type 4), line feeds (type 5), or line feeds then
/// spaces precede the `)`; before a call token, types 1 and 0 after them
/// precede the function name; and on a `PtgParen` spaces before an open
/// parenthesis (type 2), written first, precede its `(`. Any other
/// placement, type or sequence is dropped.
///
/// `tables`, when given, resolves a PtgList table reference by id into a
/// structured reference (`io/xlsb/ptg_list.h`); without it one is
/// `kIoXlsbUnsupportedPtg`.
///
/// `sx_name`, when given, builds the operand a `PtgSxName` token stands for from
/// its u32 name index; without it that token is `kIoXlsbUnsupportedPtg`.
///
/// `host_local_names`, when given, is `local_name_positions(name_table,
/// host_itab)`, built once by a caller decoding many formulas of one sheet;
/// without it the decoder builds it on first need.
///
/// `keep_area_order` keeps each area's corners as stored, as Excel reads a cell formula. Without it an area loads
/// top-left corner first, as names, conditional formats, validations and shared-formula members still do.
///
/// Errors:
///   * `kIoXlsbUnsupportedPtg` — a token outside the supported set
///     (PtgTbl, unsupported `PtgNameX`, PtgMemFunc materialisation/...), or a 3-D
///     reference whose ExternSheet entry names an external workbook.
///   * `kIoXlsbRecordTruncated` — a token's payload would overrun
///     `ptgs` or `rgcb`.
///   * `kIoXlsbCorrupt` — the operand stack is unbalanced (too few
///     operands for an operator, or not exactly one value remaining).
///   * `kOutOfMemory` — arena allocation failed.
Expected<parser::AstNode*, Error> decode_ptgs(
    ByteSpan ptgs, ByteSpan rgcb, Arena& arena, const std::vector<std::string>& sheet_names,
    const std::vector<XlsbName>& name_table, const std::vector<XlsbSheetRange>& sheet_ranges,
    const XlsbExternalBooks& external_books, std::int32_t host_itab = -1,
    std::optional<PtgBaseCell> base = std::nullopt, parser::FormulaWhitespace* whitespace = nullptr,
    const std::vector<TableMetadata>* tables = nullptr, SxNameOperandHook sx_name = nullptr,
    const std::vector<std::size_t>* host_local_names = nullptr, bool keep_area_order = false);

/// Positions in `name_table` of the entries local to sheet `itab`, in table order.
std::vector<std::size_t> local_name_positions(const std::vector<XlsbName>& name_table, std::int32_t itab);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PTG_READER_H_
