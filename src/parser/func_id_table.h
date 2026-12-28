//
// MS-XLSB function-id ↔ name mapping. `BrtCellFmla`'s embedded `PtgFunc`
// and `PtgFuncVar` tokens carry a 16-bit function id (rather than a
// textual name) drawn from a stable enumeration that goes back to the
// XLS binary format. This module exposes a flat `constexpr` table sorted
// by id so the Reader can resolve `PtgFunc(id)` to a name and the Writer
// can do the reverse.
//
// The table covers the classic Excel function set up to ~0x17F. Newer
// (`_xlfn.*`) functions live in higher id ranges and are added here as
// they become Reader/Writer-relevant. Unknown ids are surfaced by
// returning `nullptr`; the caller's policy (the Reader emits `#NAME?`)
// lives outside this table.
//
// Design references:
//   * [MS-XLSB] §2.5.97.74 (PtgFunc) and §2.5.97.75 (PtgFuncVar)
//   * [MS-XLS] §2.5.198.16 (Cetab — historical id assignments)

#ifndef FORMULON_PARSER_FUNC_ID_TABLE_H_
#define FORMULON_PARSER_FUNC_ID_TABLE_H_

#include <cstdint>
#include <string_view>

namespace formulon {
namespace parser {

/// The [MS-XLS] table a function id indexes: `kFtab` for functions (the ids
/// `PtgFunc` / `PtgFuncVar` carry), `kCetab` for macro-sheet commands.
enum class FuncTab : std::uint8_t { kFtab, kCetab };

/// One row of the function-id mapping.
///
///   * `id`        — 16-bit MS-XLSB function id ([MS-XLSB] §2.5.97.74).
///   * `name`      — uppercase Excel function name (`"SUM"`, `"VLOOKUP"`, …).
///                   Pointer references a static string literal with
///                   program lifetime.
///   * `arg_min`   — minimum arity. For `PtgFunc` (fixed-arity) this is
///                   also the exact arity; for `PtgFuncVar` it's the
///                   floor.
///   * `arg_max`   — maximum arity. For variadic functions (`variadic =
///                   true`) the maximum is logically unbounded; we
///                   record `255` as a sentinel.
///   * `variadic`  — whether the function is encoded with `PtgFuncVar`
///                   (variable arity, length byte preceding the id) or
///                   with `PtgFunc` (fixed arity baked into the id).
///
/// Rows are written in the order above; the members are stored pointer first
/// so the one-byte fields pack behind `id` without padding.
struct XlsbFuncEntry {
  constexpr XlsbFuncEntry(std::uint16_t row_id, const char* row_name, std::uint8_t min_args, std::uint8_t max_args,
                          bool is_variadic, FuncTab table = FuncTab::kFtab, bool is_macro_only = false)
      : name(row_name),
        id(row_id),
        arg_min(min_args),
        arg_max(max_args),
        variadic(is_variadic),
        kind(table),
        macro_only(is_macro_only) {}

  const char* name;
  std::uint16_t id;
  std::uint8_t arg_min;
  std::uint8_t arg_max;
  bool variadic;
  /// The [MS-XLS] table `id` indexes.
  FuncTab kind;
  /// Refused as a worksheet call in Excel 365; `lookup_func_by_id` and
  /// `lookup_func_by_name` skip such a row, so the codec never reads it.
  bool macro_only;
};
static_assert(sizeof(XlsbFuncEntry) <= sizeof(const char*) + 8U, "XlsbFuncEntry rows must stay unpadded");

/// Number of rows in the dispatch table. Exposed so tests can assert
/// the table is sorted without hard-coding the count.
extern const std::size_t kXlsbFuncEntryCount;

/// Pointer to the first row of the table; the table is sorted by
/// (`kind`, `id`) for O(log N) binary-search lookup.
extern const XlsbFuncEntry* const kXlsbFuncEntries;

/// Returns the row of table `kind` whose `id` matches, or `nullptr` when no
/// row matches or the row is `macro_only`.
const XlsbFuncEntry* lookup_func_by_id(FuncTab kind, std::uint16_t id);

/// Returns the `kFtab` row whose `name` matches case-insensitively, or
/// `nullptr` when no row matches or the row is `macro_only`. Binary search over a name index
/// built on first use.
///
/// Rows carry the name Excel stores, one-to-one with ids in both directions.
const XlsbFuncEntry* lookup_func_by_name(std::string_view name);

/// Returns the row of either table whose `name` matches case-insensitively,
/// `macro_only` rows included, or `nullptr` when no row matches. No name
/// appears in both tables.
const XlsbFuncEntry* lookup_command_by_name(std::string_view name);

/// Returns the class Excel gives a reference passed as argument `index`
/// (0-based) of the built-in `name` (canonical spelling, any case), one of:
///   * `V` value: a direct argument and an operator's operand are value class;
///   * `R` reference: direct reference class, operands value class;
///   * `S` like `R`, but an area operand is array class;
///   * `F` forced array: direct and operands array class;
///   * `X` direct reference class, operands array class;
///   * `I` a direct or operand area is array class, a cell value class;
///   * `Y` a direct area is value class, a direct cell reference class,
///     operands as for `I`.
/// Defined for every built-in the writer calls; `V` for a name with none.
char xlsb_parameter_class(std::string_view name, std::uint32_t index);

/// `xlsb_parameter_class` as a formula saved without the dynamic-array mark
/// evaluates it: a few classic built-ins take one value where Excel 365's
/// own class passes an area through (`IFERROR(A1:A3,0)` and
/// `TRANSPOSE(A1:A3)` intersect their argument).
char xlsb_legacy_parameter_class(std::string_view name, std::uint32_t index);

/// True when argument `index` of the built-in `name` takes an array of
/// references one reference at a time when the call itself sits where an
/// array is accepted (`SUM(COUNTIF(OFFSET(A1:A3,{0;1;2},0),">0"))` counts
/// three ranges); a legacy formula takes no `@` there.
bool xlsb_iterates_references(std::string_view name, std::uint32_t index);

/// True when Excel 365 takes the result of the built-in `name` as an array
/// whatever its arguments: it marks a call with one-cell arguments as a
/// dynamic-array formula. OFFSET, the other built-in so marked, depends on
/// its size arguments instead and is not listed.
bool xlsb_returns_array(std::string_view name);

/// True when argument `index` of the built-in `name` is evaluated as an
/// array wherever the call stands: a `F`, `I`, `S`, `X` or `Y` parameter
/// (`xlsb_parameter_class`), less the listed positions that take one value
/// (XLOOKUP's match mode) and plus those that take an array under another
/// letter (GROUPBY's filter array). Rule and validation formulas give an
/// operand there array class (`AND(A2>0)` -> 0x6C).
bool xlsb_argument_array_context(std::string_view name, std::uint32_t index);

/// True when a call to the built-in `name` returns a reference or an array,
/// so its arguments do not take an enclosing array evaluation: under `IF`,
/// `ABS(A2)` reads A2 as an array (0x6C) and `INDEX(A2:B2,A2)` reads its
/// row number as one value (0x4C).
bool xlsb_result_ends_array_context(std::string_view name);

/// True when a defined name whose value is a call to the built-in `name`
/// carries `fCalcExp` in Excel 365's `BrtName` (see
/// `name_sets_calc_exp`), whatever the call's arguments.
bool xlsb_sets_calc_exp(std::string_view name);

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_FUNC_ID_TABLE_H_
