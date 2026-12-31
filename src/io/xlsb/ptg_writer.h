//
// Parser AST -> MS-XLSB Ptg stream encoder. The exact inverse of
// `ptg_reader.h`: a post-order walk of the AST emits operand tokens
// first, then the operator / function token that consumes them, so the
// resulting `rgce` byte stream decodes back to a structurally
// equivalent AST.
//
// The encoder is matched byte-for-byte with the decoder in this module
// (the two are the engine's own private round-trip pair); the on-wire
// shapes follow [MS-XLSB] §2.5.97 for the common token set but the
// decoder is the authoritative consumer, so the encoder need only stay
// consistent with it.
//
// A structured reference lowers to PtgList through `SheetRangeTable::tables`
// (`io/xlsb/ptg_list.h`). Tokens the AST can carry but the encoder cannot
// lower (a structured reference to an unknown table, implicit-intersection,
// optional LAMBDA parameters) return `kIoXlsbUnsupportedPtg` rather
// than silently dropping data; the cell writer surfaces that as a hard
// failure through `write_xlsb`'s `Expected` return.

#ifndef FORMULON_IO_XLSB_PTG_WRITER_H_
#define FORMULON_IO_XLSB_PTG_WRITER_H_

#include <cstddef>
#include <cstdint>
#include <functional>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "io/xlsb/ptg.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/function_ref.h"

namespace formulon {

struct TableMetadata;

namespace io {
namespace xlsb {

/// Hash and equality under `collection_names::fold_key`: a name spelled in
/// another case reaches the entry of the spelling stored first. A spelling
/// equal only under the wide fold misses the key; `find_name_key` adds that
/// resolver step.
struct NameKeyHash {
  std::size_t operator()(std::string_view name) const { return collection_names::fold_hash(name); }
};
struct NameKeyEqual {
  bool operator()(std::string_view lhs, std::string_view rhs) const noexcept {
    return collection_names::equal(lhs, rhs);
  }
};

/// A set of names compared like defined names.
using NameSet = std::unordered_set<std::string, NameKeyHash, NameKeyEqual>;

/// The `fCalcExp` bit each `_xlfn.` / `_xlpm.` / `_xleta.` placeholder takes from its first occurrence in collection
/// order (`collect_ptg_names`): set inside an argument of a user-function call (LAMBDA, LET, a LAMBDA call, a hidden
/// `_xlfn.` function, an add-in, a name or unknown call), clear at the top level or under only built-ins. An implied
/// `@`'s SINGLE takes it from its operand through `single_operand_sets`.
struct PlaceholderMarks {
  std::unordered_map<std::string, bool, NameKeyHash, NameKeyEqual> bits;
  std::function<bool(const parser::AstNode& operand)> single_operand_sets;
};

/// Maps a name (a genuine defined name, or a hidden `_xlfn.*` /
/// `_xlpm.*` future-function / LET-parameter placeholder) to its
/// 1-based `BrtName` declaration index, compared like defined names.
/// Shared between the encoder (`encode_ptgs`, which emits
/// `PtgName(ilbl)` for any lookup hit) and the top-level writer (which
/// emits the matching `BrtName` records into `xl/workbook.bin`'s globals).
using NameTable = std::unordered_map<std::string, std::uint32_t, NameKeyHash, NameKeyEqual>;

/// The wide-fold step of `find_name_key` alone, for a caller that tries
/// several case-fold keys before any wide one.
template <typename Map>
typename Map::const_iterator find_wide_name_key(const Map& map, std::string_view key) {
  auto found = map.end();
  for (auto it = map.begin(); it != map.end(); ++it) {
    if (sheet_names::wide_equal(it->first, key)) {
      if (found != map.end()) {
        return map.end();
      }
      found = it;
    }
  }
  return found;
}

/// The entry of `map` (a `NameTable` or another name-keyed map) for `key`:
/// the case-fold key, else the one entry whose key equals `key` under the wide
/// fold (`sheet_names::wide_equal`), else `map.end()` (none, or ambiguous).
template <typename Map>
typename Map::const_iterator find_name_key(const Map& map, std::string_view key) {
  if (const auto it = map.find(std::string(key)); it != map.end()) {
    return it;
  }
  return find_wide_name_key(map, key);
}

/// `NameTable` key of the defined-name record scoped to 0-based sheet
/// `itab` (`-1`: workbook scope) spelling `name`. A sheet-qualified
/// reference (`Sheet2!Local`) encodes through these keys; `!` never occurs
/// in a defined name, so they cannot collide with one.
std::string sheet_scoped_name_key(std::int32_t itab, std::string_view name);

/// One `BrtExternSheet` XTI: the book it qualifies and the span of that
/// book's sheets. `book` is 0 for this workbook, else the 1-based position
/// of an external link in `SheetRangeTable::links`; the supporting-book
/// index the file stores follows from where `BrtSupSelf` sits among the
/// links (see `workbook_bin_writer.cpp`). A
/// single-sheet qualified reference (`Sheet1!A1`) stores `first == last`, a
/// genuine 3-D range (`Sheet1:Sheet3!A1`) the full span, and a book-scope
/// `PtgNameX` `kXtiNoSheet` for both. A span is stored first-to-last
/// whatever order its text names it in: Excel does not open an .xlsb whose
/// 3-D sheet pair is stored last-to-first.
struct XtiEntry {
  std::uint32_t book = 0;
  std::int32_t first = 0;
  std::int32_t last = 0;

  XtiEntry() = default;
  XtiEntry(std::uint32_t book_in, std::int32_t first_in, std::int32_t last_in) noexcept
      : book(book_in),
        first(first_in <= last_in || last_in < 0 ? first_in : last_in),
        last(first_in <= last_in || last_in < 0 ? last_in : first_in) {}

  bool operator==(const XtiEntry& other) const noexcept {
    return book == other.book && first == other.first && last == other.last;
  }
};

/// What a formula can name inside one saved external link.
struct XlsbLinkTables {
  /// `ExternalLinkRecord::index` of the link.
  std::uint32_t index = 0;
  /// The supporting workbook's sheets; an XTI's span indexes these.
  std::vector<std::string> sheet_names;
  /// The defined names its part lists: the cached ones in cache order, then
  /// any a formula names that the cache lacks. `PtgNameX` names entry `i`
  /// as `ilbl == i + 1`.
  std::vector<std::string> names;
  /// The `sheet_names` entry an external table reference's XTI names: the
  /// one spelled as the supporting file's name without its extension, when
  /// it is the last entry; -1 until a table reference appends `table_stem`.
  int table_itab = -1;
  /// The entry a table reference appends when `table_itab` is -1; empty when
  /// the file has no name, the link has no sheet entry, or a sheet spelled as
  /// it is not the last entry, and such a reference is not encoded.
  std::string table_stem;
};

/// A table part kept verbatim, as much of it as a structured reference needs.
/// Filled by `xlsb_retained_tables` (table_records.h).
struct XlsbRetainedTable {
  std::uint32_t id = 0;
  std::string name;
  std::string display_name;
  /// A1 range of the table; empty when the range is unprintable.
  std::string ref;
  /// 0-based sheet whose relationships name the part; unset when none does.
  std::optional<std::size_t> sheet_index;
  /// Column captions in table order.
  std::vector<std::string> columns;
  /// The cells its formulas name, each with the 0-based sheet holding them. A range over several sheets keeps its
  /// coordinates under every edit and is left out.
  std::vector<std::pair<std::size_t, MergeRange>> formula_cells;
  /// A formula could not be read to its end, so it may name any cell of any sheet.
  bool formula_cells_unknown = false;
};

enum class HostRecalc : std::uint8_t { kAbsent, kRegistered, kAlways };

/// A borrowed lookup for the callee as written in the formula, on the Excel host being written for.
struct HostFunctionRecalc {
  HostRecalc (*lookup)(const void* context, std::string_view name) = nullptr;
  const void* context = nullptr;
  /// A built-in this host lacks (`FILTERXML` on Mac) is an unknown call.
  ExcelHost excel = ExcelHost::kWin365;
};

/// Mirrors `xl/workbook.bin`'s `BrtExternSheet` table: `xti[i]` is the
/// entry a `PtgRef3d` / `PtgArea3d` / `PtgNameX` token resolves via
/// `ixti == i`. Built once per workbook by `collect_ptg_sheet_ranges`
/// (mirroring `NameTable` / `collect_ptg_names`) so every sheet's cell
/// encoder and the `BrtExternSheet` record the top-level writer emits agree
/// on `ixti` assignments.
struct SheetRangeTable {
  std::vector<XtiEntry> xti;
  /// The external links the package saves, in the order their parts and
  /// `BrtSupBookSrc` records are written.
  std::vector<XlsbLinkTables> links;
  /// Add-in supporting books after the package links, with names in ilbl order.
  std::vector<std::vector<std::string>> addin_books;
  /// Returns zero-based book and name positions for a modeled add-in call.
  std::optional<std::pair<std::size_t, std::size_t>> find_addin_name(std::string_view name) const;
  /// Maps a cross-workbook reference's directory and book to the
  /// `ExternalLinkRecord::index` it names; unset when there are no links.
  parser::ExternalBookIndexer indexer{nullptr, nullptr};
  /// The workbook's tables, which a structured reference (PtgList) names by
  /// id and whose sheets it needs an XTI for; null when there are none.
  const std::vector<TableMetadata>* tables = nullptr;
  /// Table parts kept verbatim: structured references that no model table
  /// resolves fall back to them.
  std::vector<XlsbRetainedTable> retained_tables;
  /// `idList` values of `retained_tables`, which no model table may take.
  std::unordered_set<std::uint32_t> reserved_table_ids;
};

/// 1-based position in `table.links` of the link the cross-workbook
/// reference `node` names; 0 when no saved link matches.
std::uint32_t external_link_position(const SheetRangeTable& table, const parser::AstNode& node);
/// The same for the link of the book `path` / `book` spell (an external `#REF!` site).
std::uint32_t external_link_position(const SheetRangeTable& table, std::string_view path, std::string_view book);

/// 0-based index of `sheet` among `link.sheet_names` under ASCII case
/// folding, as Excel matches sheet names; -1 when absent.
int external_sheet_index(const XlsbLinkTables& link, std::string_view sheet);

/// `ilbl` of `name` in `link.names` under ASCII case folding; 0 when absent.
std::uint32_t external_name_ilbl(const XlsbLinkTables& link, std::string_view name);

/// Ptg class of a formula's own root token (the whole formula, or a bare
/// reference an enclosing function/operator does not consume). Per
/// real Excel 365 output: a cell formula's root promotes to value
/// class (`kValue`); a `BrtName` defined-name body's root stays reference
/// class (`kReference`). See `encode_ptgs`'s doc comment.
enum class PtgRootClass : std::uint8_t {
  kValue,
  kReference,
};

/// How the formula evaluates arrays, which decides an operator's operand
/// class inside a function: a dynamic-array formula gives an area
/// operand array class where the parameter takes arrays
/// (`SUM(A1:A2*2)` -> 0x65); a legacy formula (`Cell::dynamic_array` clear)
/// intersects it, value class (0x45), except under a forced-array parameter
/// such as SUMPRODUCT's. A legacy formula also stores no `@` where Excel's
/// own implied one stands (`legacy_intersections`); a legacy CSE block
/// (`kLegacyArray`) intersects nothing, so every written `@` is kept. A
/// conditional-format formula (`kConditionalFormat`) and a custom
/// data-validation formula entered through the object model (`kValidation`
/// with a value root) give a token
/// outside a reference-class slot array class where its slot evaluates as an
/// array (`Slot::array`), a cell or a name included, and value class elsewhere
/// (`AND(H2>Lim)` -> 0x6C / 0x63, `ISNUMBER(MATCH(A2,B2:C2,0))` stores A2 as
/// 0x4C). A list validation's source (`kValidation` with a reference root)
/// and a validation formula read from a file (`kLoadedValidation`, as Excel
/// saves one it opened: `SUM($A$1:$A$3*2)>5` stores the area as 0x45) are
/// legacy formulas whose LET bindings and body evaluate as an array
/// (`LET(x,A2,x>0)` stores x as 0x63).
enum class PtgEvaluation : std::uint8_t {
  kDynamicArray,
  kLegacy,
  kLegacyArray,
  kConditionalFormat,
  kValidation,
  kLoadedValidation,
};

/// Maps a `NameRef` node to a `PtgSxName` index, or nullopt to resolve it as a defined name.
using NameOperandHook = FunctionRef<std::optional<std::uint32_t>(const parser::AstNode&)>;

/// Result of `encode_ptgs`: the main token stream plus the array-
/// constant extra-data area a `CellParsedFormula` appends after it.
struct EncodedFormula {
  /// The `rgce` Ptg token stream.
  std::vector<std::uint8_t> rgce;
  /// The `rgcb` extra-data area `PtgArray` tokens in `rgce` reference
  /// (rows/cols + tagged elements, consumed by the decoder in
  /// encounter order). Empty when the formula carries no array
  /// constants. The caller emits this as the `CellParsedFormula`'s
  /// `cb` (byte length) + `rgcb` (payload) trailer, after `cce` + `rgce`.
  std::vector<std::uint8_t> rgcb;
};

/// Walks `node`'s AST appending, in encounter order, every name a
/// `PtgName` reference will be needed for while encoding it:
///
///   * A `Call` node naming one of the enumerated future functions
///     (`io/future_functions.h`: XLOOKUP, TEXTJOIN, CONCAT, IFS,
///     SEQUENCE, ...), which Excel stores as a hidden `_xlfn.*` name
///     rather than a function id.
///   * An unqualified `NameRef` (an ordinary defined-name reference, e.g.
///     `Rate`) or a self-book `[0]!Rate`. A sheet-qualified one resolves
///     through a scoped key instead (`collect_sheet_qualified_names`).
///
///   * A callee with no function id (`Fn(3)`): a named LAMBDA, or a name no
///     one defined. Unknown function names are collected separately through
///     `user_function_names`; the workbook writer appends one empty `BrtName`
///     stub per wide-fold class in fold order.
///
///   * The hidden `_xlfn.LET` / `_xlfn.LAMBDA` callee and one
///     `_xlpm.<param>` placeholder per LET binding or LAMBDA parameter.
///
///   * The hidden `_xleta.<NAME>` of each of `function_values`
///     (`function_value_refs`), a built-in named as a value.
///
/// Names already present in `seen` are skipped (both to dedupe and so
/// callers can pre-seed `seen` with names that already have an assigned
/// `ilbl`, e.g. from the workbook's existing defined-name table).
///
/// `user_function_names` receives unknown call names instead of adding them
/// to `names`; the workbook writer appends those stubs after the existing
/// hidden and ordinary name slots. `marks` records each newly collected name's `fCalcExp` bit.
void collect_ptg_names(const parser::AstNode& node, std::vector<std::string>& names, NameSet& seen,
                       const std::vector<const parser::AstNode*>* function_values,
                       std::vector<std::string>& user_function_names, PlaceholderMarks& marks);

/// Adds a name once per wide-fold class, preserving the first spelling.
void add_wide_name(std::string_view name, std::vector<std::string>& names);

/// True when `_xludf.` prefixes a function recognized by this writer.
bool udf_storage_call_is_known(std::string_view name);

/// `_xll.` call-name helpers shared by workbook collection and Ptg emission.
std::string_view xlsb_addin_function_name(std::string_view name);
/// Stored name for a call: drops `_xludf.` only for a genuinely unknown function.
std::string_view xlsb_user_function_record_name(std::string_view name);

/// `collect_ptg_names` without the self-book `[0]!Rate`: every name the
/// formula resolves from its own scope.
void collect_scope_resolved_names(const parser::AstNode& node, std::vector<std::string>& names, NameSet& seen);

/// Appends every distinct sheet-qualified defined-name reference in `node`
/// (`Sheet2!Rate`, `Sheet2!Fn(3)`) as `(sheet, name)`, in encounter order.
/// Excel stores an undefined one against an empty `BrtName` stub scoped to
/// that sheet, which the writer has to emit.
void collect_sheet_qualified_names(const parser::AstNode& node,
                                   std::vector<std::pair<std::string, std::string>>& qualified);

/// Walks `node`'s AST appending, in encounter order, every distinct
/// `(itabFirst, itabLast)` sheet-range pair a qualified reference will
/// need an `ixti` for while encoding it: a single-sheet `Ref` whose
/// `sheet` is non-empty contributes `(itab, itab)`; a `Ref3D` node
/// contributes its full `(begin, end)` span; a sheet-qualified defined
/// or self-book name (`Sheet2!Rate`, `[0]!Rate`) contributes the sheetless
/// `(-2, -2)` entry its `PtgNameX` resolves through. A cross-workbook
/// reference contributes the same shapes against its link's sheets, and a
/// name the link's cache lacks is appended to that link's `names`.
/// `sheet_names` resolves a sheet display name to its 0-based index; a name
/// absent from `sheet_names` is skipped here (the encode fails later with a
/// precise error instead of silently fabricating an entry). `seen` dedupes
/// (both across one call and across callers pre-seeding it), and
/// `ranges.xti`'s index order becomes the `ixti` assignment `encode_ptgs`
/// consults via `sheet_ranges`. With `own_itab` set, an unqualified
/// reference contributes `(own_itab, own_itab)` too, as a conditional-format
/// or data-validation formula's references do in Excel's table.
void collect_ptg_sheet_ranges(const parser::AstNode& node, const std::vector<std::string>& sheet_names,
                              SheetRangeTable& ranges, std::unordered_set<std::uint64_t>& seen,
                              std::int32_t own_itab = -1);

/// Adds the `(itab, itab)` entry, deduped through `seen`, at the point a
/// sheet's own range joins Excel's table (see `BuildNameAndSheetRangeTables`).
void collect_own_sheet_range(std::int32_t itab, SheetRangeTable& ranges, std::unordered_set<std::uint64_t>& seen);

/// `d` as the integer `PtgInt` stores for a literal (1..65535); 0 for any
/// other number.
inline std::uint32_t positive_ptg_int(double d) {
  return d >= 1.0 && d <= 65535.0 && d == static_cast<double>(static_cast<std::uint32_t>(d))
             ? static_cast<std::uint32_t>(d)
             : 0U;
}

/// What a formula can know of a defined name from the name's own formula,
/// without evaluating it.
struct NameShape {
  /// The name stands for one value: a one-cell reference or a constant.
  bool scalar = false;
  /// Rows and columns of the one plain rectangle it refers to; 0 otherwise.
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  /// The integer its formula is, when that is a literal Excel stores as
  /// `PtgInt` (1..65535); 0 otherwise.
  std::uint32_t positive_int = 0;
  /// Its formula computes a value rather than naming cells
  /// (`name_formula_computes_value`).
  bool computed = false;
  /// Excel stores the name with `fCalcExp` (`name_sets_calc_exp`).
  bool calc_exp = false;
  /// The name is defined.
  bool defined = false;
  /// Its formula is recalculated every time (`FormulaRecalcFlags::always_calculates`).
  bool always_calculates = false;
  /// Its formula calls a registered host function.
  bool calls_registered_host = false;
};

/// True when a defined name's formula `body` computes a value rather than
/// naming cells: a LAMBDA, an operator, an array constant, a call of a
/// built-in (one that returns a reference, such as INDEX, included), or a LET
/// giving one of these or a constant. A reference parameter takes such a name
/// element by element (`T(nm)`, `AREAS(nm)`).
bool name_formula_computes_value(const parser::AstNode& body);

/// The `NameShape` of the defined name a `NameRef`, `[0]!Name` or name-call
/// node refers to. An empty one takes every name as an unknown, multi-cell
/// reference.
using NameShapes = std::function<NameShape(const parser::AstNode& name)>;

/// True when Excel 365 enters the cell formula `root` as a dynamic-array
/// formula (`cm` / `BrtCellMeta`): its result may be more than one value, or
/// it evaluates a multi-valued operand where a formula without the mark
/// would intersect it (`=SUM(A1:A2*2)`).
bool formula_is_dynamic_array(const parser::AstNode& root, const NameShapes& names);

/// The `NameRef`s in `root` that name a built-in function as a value
/// (`=TYPE(SUM)`): unqualified, bound by no enclosing LET / LAMBDA, and
/// naming no defined name `names` knows. Excel stores each as
/// `_xleta.<NAME>`.
std::vector<const parser::AstNode*> function_value_refs(const parser::AstNode& root, const NameShapes& names);

/// True when Excel 365 sets `fCalcExp` on a defined name whose formula is
/// `root` (name by name): its value is a call to a built-in
/// `xlsb_sets_calc_exp` lists or through a name, a LET, a LAMBDA or a call
/// to one, or a spill
/// reference, reached from the root through operators but not parentheses;
/// or it refers anywhere to a defined name `names` says carries it.
bool name_sets_calc_exp(const parser::AstNode& root, const NameShapes& names);

/// Formula recalc properties consumed by stored-cell metadata.
struct FormulaRecalcFlags {
  /// Excel 365 recalculates the formula every time, and so stores it with `ca="1"` in .xlsx: it calls a volatile
  /// function, one that is neither built in nor defined, or a reference (`A1(1)`), or refers to a defined name whose
  /// formula `names` says is recalculated every time. A registered host adds an always-calculate cause when it is
  /// marked `recalc_always`; the non-host causes remain in effect.
  bool always_calculates;
  bool calls_registered_host;
};

/// Combines host-function state and other always-calculate causes for a formula.
FormulaRecalcFlags formula_recalc_flags(const parser::AstNode& root, const NameShapes& names, HostFunctionRecalc host);

/// The nodes of `root`, a cell formula without the dynamic-array mark, that
/// Excel 365 shows behind an implicit-intersection `@` (its formula2 text):
/// an area, a multi-cell name or an array-returning call where an area would
/// be value class. A written `@` node is listed itself when it stands where
/// Excel's own would, so a legacy writer can drop it; in document order.
std::vector<const parser::AstNode*> legacy_intersections(const parser::AstNode& root, const NameShapes& names);

/// Encodes the AST rooted at `node` into an `rgce` Ptg byte stream (plus
/// its `rgcb` array-constant extra data, see `EncodedFormula`).
/// `sheet_names` maps a sheet display name to its 0-based index.
/// `sheet_ranges` maps a resolved `(itabFirst, itabLast)` pair to its
/// `ixti` (its index in the table, built by `collect_ptg_sheet_ranges`);
/// a qualified reference whose sheet(s) are not present in
/// `sheet_ranges` fails the encode rather than fabricating an entry. (In
/// practice the cell writer passes a table built from every formula in
/// the workbook, so any sheet referenced by a live formula resolves.)
/// `name_table` resolves `NameRef` nodes and future-function `Call`
/// callees to a `PtgName` `ilbl` (see `collect_ptg_names`); a name
/// absent from the table fails the encode. `root_class` selects whether
/// a bare reference/range that is `node` itself (not consumed by any
/// enclosing function or operator) promotes to value class -- see
/// `PtgRootClass`.
///
/// With a `base` cell (a conditional-format or data-validation formula,
/// see `PtgBaseCell`), a same-sheet cell or area reference with any
/// relative axis becomes `PtgRefN` / `PtgAreaN`: a relative axis stores its
/// offset from `base` modulo the grid, an absolute one the index itself. A
/// fully absolute reference, and every reference without a base, keeps
/// `PtgRef` / `PtgArea`.
///
/// `name_operand`, when set, is asked about every unqualified `NameRef`; an
/// index it returns is emitted as `PtgSxName` instead of resolving the name.
///
/// `host` is the Excel host the formula is written for: a call it binds to a
/// built-in stays a call inside a LET / LAMBDA scope of the same name.
///
/// `host_itab` is the sheet holding the formula (-1: none). A self-book
/// `[0]!Name` on a sheet with its own local `Name` is the workbook-scoped
/// name that local one hides, which Excel stores as a `PtgName`.
///
/// Returns `kIoXlsbUnsupportedPtg` for any node kind outside the
/// supported set (see header banner). The error context names the
/// offending node kind. `names` feeds the shapes that decide a call's class
/// and a legacy formula's `legacy_intersections`.
///
/// `source`, when given, is the text `node` was parsed from (without the
/// `=`); its whitespace is stored as `PtgAttrSpace` where Excel keeps it.
/// A run of spaces, of line feeds, or line feeds then spaces: before an
/// operand token (at the start, after an operator, `(`, or the `,` of a
/// call, a union or a LET value or body), before a function name in the same
/// places (written after the arguments), before a binary operator or `%`,
/// before a `)` that follows an operand, and inside an empty call. A run of
/// spaces: before the `(` of a parenthesised operand, and beyond the one
/// space of an intersection; and between a `:` and a function name, stored
/// before the `:` as well. Other whitespace around `:`, before a `,`, at the
/// end and inside an array constant is dropped as Excel drops it; so is
/// whitespace in any other position (before a LET name, inside LAMBDA). A volatile formula
/// opening with a whitespace attr stores it as `PtgAttrSpaceSemi`.
Expected<EncodedFormula, Error> encode_ptgs(const parser::AstNode& node, const std::vector<std::string>& sheet_names,
                                            const SheetRangeTable& sheet_ranges, const NameTable& name_table,
                                            PtgRootClass root_class, ExcelHost host,
                                            std::optional<PtgBaseCell> base = std::nullopt,
                                            PtgEvaluation evaluation = PtgEvaluation::kDynamicArray,
                                            const NameShapes& names = NameShapes(), std::string_view source = {},
                                            NameOperandHook name_operand = nullptr, std::int32_t host_itab = -1);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PTG_WRITER_H_
