// Encoder state shared by the `ptg_encoder_*.cpp` translation units, which split
// `Encoder`'s members by Ptg operand family. Not a public API.

#ifndef FORMULON_IO_XLSB_PTG_ENCODER_H_
#define FORMULON_IO_XLSB_PTG_ENCODER_H_

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_operand_class.h"
#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace detail {

inline constexpr const char* kCtx = "context=xlsb_ptg_writer";

constexpr std::uint8_t kPtgTypeMask = 0x1FU;

/// `reference_class_ptg` carrying the class bits `cls` instead.
constexpr std::uint8_t ClassedPtg(std::uint8_t reference_class_ptg, std::uint8_t cls) {
  return static_cast<std::uint8_t>((reference_class_ptg & kPtgTypeMask) | cls);
}

Error unsupported_node(const char* kind);

std::uint8_t error_wire_code(ErrorCode e);

class Encoder {
 public:
  Encoder(const parser::AstNode& root, const std::vector<std::string>& sheet_names, const SheetRangeTable& sheet_ranges,
          const NameTable& name_table, PtgRootClass root_class, ExcelHost host, std::optional<PtgBaseCell> base,
          PtgEvaluation evaluation, const NameShapes& names, parser::FormulaWhitespace whitespace,
          NameOperandHook name_operand, std::int32_t host_itab);

  /// Emits `node`, then `PtgParen` wherever the formula text parenthesises
  /// it: Excel renders a formula from its tokens, and without `PtgParen`
  /// shows `(1+2)*3` as `1+2*3`.
  Expected<void, Error> emit(const parser::AstNode& node);

  EncodedFormula take() { return EncodedFormula{std::move(out_), std::move(extra_)}; }

  void emit_attr_semi();

  /// Drops the leading `PtgAttrSemi` when a `PtgAttrSpace` follows it, which
  /// then carries the volatile flag as `PtgAttrSpaceSemi`.
  void fold_attr_semi();

 private:
  /// True when the source kept whitespace at `slot` of `node`.
  bool has_space(const parser::AstNode& node, parser::WhitespaceSlot slot) const;

  /// Emits one `PtgAttrSpace` per whitespace run kept at `slot` / `index`
  /// of `node`, in order.
  void emit_space(const parser::AstNode& node, parser::WhitespaceSlot slot, std::uint16_t index = 0);

  Expected<void, Error> emit_node(const parser::AstNode& node);

  /// Class of the token of a call at `slot` whose result is not taken as a
  /// reference: value at a cell formula's root, array inside an array scope,
  /// else what an operand of its shape takes at `slot` (in cell
  /// formulas: `SUM(SEQUENCE(2))` -> 0x62, `SUM(ABS(A1))` -> 0x41,
  /// `ROWS(ABS(A1))` -> 0x61).
  std::uint8_t CallClass(const parser::AstNode& node, Slot slot, bool promote);

  /// In a dynamic-array formula a single value at an `S` operand or an `I`
  /// argument takes the class an area takes there (`AND(A1>0,A1:A2>0)` and `IFERROR(A1,A1:A2)` store A1 as 0x64).
  bool MarkedAsArea(Slot slot) const { return marked_ && (slot.letter == 'I' || (slot.operand && slot.letter == 'S')); }

  /// Class of a `LET`, `#` or LAMBDA call token: as a built-in's in a cell
  /// formula or a defined name (reference class where the slot takes one
  /// and `reference_slot` says the token may return one); in another
  /// cell-relative body, reference class in a reference slot, array class in
  /// a rule's array slot; else value.
  std::uint8_t HiddenCallClass(const parser::AstNode& node, Slot slot, bool promote, bool reference_slot);

  /// The slot of a LET / LAMBDA argument and of a LAMBDA call's callee and arguments outside `measured_calls_`.
  Slot LambdaSlot() const;

  Expected<void, Error> emit_literal(const Value& v);

  /// Emits `PtgName` (reference-class) for a defined-name reference,
  /// OR — when `name` matches a LET/LAMBDA parameter currently in scope
  /// (`let_scope_`, innermost binding first) — for that parameter's
  /// hidden `_xlpm.<name>` placeholder. `name_table_` must already
  /// carry every name this encoder is asked to reference — the caller
  /// (`write_xlsb`) builds it from `collect_ptg_names` before encoding
  /// any cell, so a live `NameRef` always resolves.
  bool in_let_scope(std::string_view name) const;

  /// `cls`: the class a defined name takes where it sits (see `SlotClass`);
  /// a LET / LAMBDA parameter stays 0x23.
  Expected<void, Error> emit_name_ref(std::string_view name, std::uint8_t cls = kPtgReferenceClass);

  /// Emits `PtgNameX` for `sheet!name`, naming the record local to `sheet`
  /// when one exists, else the workbook-scoped one, which is what the
  /// reference resolves to. A name defined in neither names the empty stub
  /// record scoped to `sheet` that Excel 365 saves for it (never another
  /// sheet's definition). Excel writes a sheet-qualified name as `PtgNameX`
  /// through a book-scope `BrtExternSheet` entry rather than as `PtgName`.
  Expected<void, Error> emit_sheet_name_ref(std::string_view sheet, std::string_view name, std::uint8_t cls);

  /// Emits the self-book `[0]!name`. On a sheet whose own local name of that
  /// spelling hides the workbook-scoped one, Excel stores a `PtgName` of the
  /// workbook-scoped record; otherwise `PtgNameX` names the workbook-scoped
  /// record, else the lowest sheet's local one. An undefined name falls back to
  /// its placeholder record.
  Expected<void, Error> emit_self_book_name_ref(std::string_view name, std::uint8_t cls);

  /// The `PtgName`-family tag `tag` followed by the record index `ilbl`.
  void emit_name_ptg(std::uint8_t tag, std::uint32_t ilbl);

  /// The hidden `_xlpm.` record name of the LET / LAMBDA parameter `bare`.
  static std::string param_storage_name(std::string_view bare);

  /// The refusal for a name reference with no record in the name table.
  static Expected<void, Error> name_not_in_table(std::string_view name);

  /// Emits `PtgNameX` for record `ilbl` through the sheetless
  /// `BrtExternSheet` entry of `book` (0: this workbook's own names).
  Expected<void, Error> emit_name_x(std::uint32_t ilbl, std::uint8_t cls, std::uint32_t book = 0U);

  /// Encodes a `LambdaCall` the way Excel 365 stores any LAMBDA
  /// invocation: the callee operand (`Sheet1!Fn` / `[0]!Fn` as `PtgNameX`, or an
  /// inline `LAMBDA(...)` / curried call), then the arguments, then
  /// `PtgFuncVar` with the `id == 255` sentinel and `cparams == arity + 1`.
  Expected<void, Error> emit_lambda_call(const parser::AstNode& node, std::uint8_t cls);

  /// Encodes `Fn(args)` whose callee is a defined name or an in-scope LET /
  /// LAMBDA parameter: the callee `PtgName`, the arguments, then
  /// `PtgFuncVar(255)`, as Excel 365 saves a call to a named LAMBDA.
  Expected<void, Error> emit_name_call(const parser::AstNode& node, std::uint8_t cls, std::string_view callee_name);

  /// Encodes `_xll.NAME(args)` through the workbook's appended add-in
  /// supporting book: `PtgNameX`, the arguments, then `PtgFuncVar(255)`.
  Expected<void, Error> emit_addin_call(const parser::AstNode& node, std::string_view name, std::uint8_t cls);

  /// Encodes a `Lambda` as Excel 365 saves one: `PtgName(_xlfn.LAMBDA)`, a
  /// `PtgName(_xlpm.<param>)` per parameter, the body with the parameters
  /// in scope, then `PtgFuncVar(255)` with `cparams == params + 2`.
  /// An optional `[param]` is declared by `PtgName(_xlop.<param>)` instead.
  Expected<void, Error> emit_lambda(const parser::AstNode& node);

  /// Emits the `PtgFuncVar(255)` that closes a hidden-name-route call whose
  /// `cparams` operands (callee name-ref included) are already on the stack.
  Expected<void, Error> emit_hidden_call_tail(std::uint32_t cparams, const char* too_many, std::uint8_t cls);

  /// Encodes a `LetBinding` the same way a real Excel-365-produced
  /// `xl/worksheets/sheetN.bin` does: `PtgName(ilbl for "_xlfn.LET")`,
  /// then for each binding `PtgName(ilbl for "_xlpm.<name>")` + the
  /// value expression, then the body, then `PtgFuncVar` with
  /// `id == 255` and `cparams == 1 + 2*n + 1` (LET name-ref + `n`
  /// name/value pairs + body). Verified against real bytes — see
  /// `ptg_reader.cpp`'s LET handling in `decode_future_function`.
  Expected<void, Error> emit_let(const parser::AstNode& node, std::uint8_t cls);

  /// `cls`: the class bits the reference takes where it sits (see
  /// `SlotClass`); a cell formula's entire body is value class.
  Expected<void, Error> emit_ref(const parser::Reference& ref, std::uint8_t cls);

  /// `PtgArea` for the rectangle `first`:`last`, `PtgAreaN` for a relative one against the base cell (see
  /// `offset_whole_axes_`), or `PtgArea3d` on `sheet`.
  Expected<void, Error> emit_area_ref(const parser::Reference& first, const parser::Reference& last,
                                      std::string_view sheet, std::uint8_t cls);

  /// `ref` as a `PtgRef3d` / `PtgArea3d` corner stores it: offset from the
  /// formula's cell when the formula is cell-relative.
  parser::Reference Rebased(const parser::Reference& ref) const;

  /// `PtgRef3d` of the cell `ref` through the XTI `ixti`.
  void emit_ref3d_at(std::uint16_t ixti, const parser::Reference& ref, std::uint8_t cls);

  /// `PtgArea3d` of the rectangle `first`:`last` through the XTI `ixti`.
  void emit_area3d_at(std::uint16_t ixti, const parser::Reference& first, const parser::Reference& last,
                      std::uint8_t cls);

  /// A deleted sheet's address (`#REF!A1`, `#REF!A1:B2`, `#REF!A:A`): the
  /// reference token through the deleted-sheet XTI.
  Expected<void, Error> emit_dead_sheet_ref(const parser::RefErrorSite& site, std::uint8_t cls);

  /// A written `#REF!` with a zero location: `PtgRefErr3d` through the XTI
  /// of the sheet it names (the deleted-sheet XTI for `#REF!#REF!`, a link's
  /// for another workbook's), else `PtgRefErr`, also for a sheet the
  /// workbook lacks.
  Expected<void, Error> emit_ref_error(const parser::RefErrorSite* site, std::uint8_t cls);

  /// Encodes a `Ref3D` node over a sheet span resolved to `ixti` through
  /// `sheet_ranges_`. A single-cell tail (`Sheet1:Sheet3!A1`) emits
  /// `PtgRef3d(ixti) + RgceLoc`; a range tail (`Sheet1:Sheet3!A1:B2`) emits
  /// `PtgArea3d(ixti) + RgceArea`. `promote`: see `emit_ref`.
  Expected<void, Error> emit_ref3d(const parser::AstNode& node, bool promote);

  /// Encodes a cross-workbook reference through the XTI naming its link: a
  /// defined name as `PtgNameX` into the link part's name list, a cell or
  /// rectangle as `PtgRef3d` / `PtgArea3d` over the link's sheets, a table as
  /// a nonresident `PtgList` over the link's file-stem sheet (see
  /// `XlsbLinkTables::table_itab`). A span across
  /// sheets keeps reference class, as a local 3-D one does.
  Expected<void, Error> emit_external_ref(const parser::AstNode& node, std::uint8_t cls, bool promote);

  /// Resolves `sheet`'s single-sheet-qualified `ixti` (stored in
  /// `sheet_ranges_` as `(itab, itab)`), so single- and multi-sheet
  /// qualified references share the same `ixti` numbering space. See
  /// the `SheetRangeTable` doc comment for why: once the workbook emits
  /// any `BrtExternSheet` entry, the reader interprets every `ixti` as a
  /// table index rather than a direct sheet index, so a single-sheet ref
  /// cannot fall back to a bare index once a genuine 3-D range exists
  /// anywhere in the same workbook.
  Expected<std::uint16_t, Error> resolve_single_sheet_ixti(std::string_view sheet);

  Expected<std::uint16_t, Error> resolve_range_ixti(int itab_first, int itab_last, std::uint32_t book = 0U);

  /// Non-`Expected` variant for callers (the `PtgArea` fast path) that
  /// fall back to a different encoding on a lookup miss rather than
  /// failing outright. Returns -1 when `(itab_first, itab_last)` is not
  /// in `sheet_ranges_` for `book` (0: this workbook).
  int try_resolve_range_ixti(int itab_first, int itab_last, std::uint32_t book = 0U) const;

  /// Emits an operator's operand; `slot` is where the operator sits.
  Expected<void, Error> emit_operand(const parser::AstNode& node, Slot slot);

  Expected<void, Error> emit_unary(const parser::AstNode& node, Slot slot);

  Expected<void, Error> emit_binary(const parser::AstNode& node, Slot slot);

  /// `cls`: the class of the fast-path Area/Area3d collapse (see
  /// `emit_ref`). A root the general form wraps, `operand+operand+PtgRange`,
  /// in a value-class `PtgMemFunc` instead (`promote`; both as in real
  /// Excel 365); `name_wrap` wraps it in a reference-class one, as a defined
  /// name's body stores it at its root and in a reference-class slot.
  Expected<void, Error> emit_range(const parser::AstNode& node, bool promote, std::uint8_t cls, bool name_wrap);

  /// Emits `node` after the memory token just written, back-filling the
  /// token's trailing `cce`.
  Expected<void, Error> emit_wrapped_range(const parser::AstNode& node);

  /// Back-fills the `cce` placeholder at `cce_at` with the byte length of
  /// what the memory token covers.
  Expected<void, Error> patch_memory_cce(std::size_t cce_at);

  /// Emits a `:` chain token by token, as Excel tokenises it: each area
  /// token as one reference-class operand (`A1:B2:C3:D4` is two areas),
  /// every other operand on its own, and a `PtgRange` after each token but
  /// the first.
  Expected<void, Error> emit_range_tokens(const parser::AstNode& node);

  /// Emits operands `i` and `i + 1` of `node`, an area token, as one
  /// PtgArea / PtgAreaN / PtgArea3d; sets `*emitted` false, writing nothing,
  /// when the pair has no area encoding.
  Expected<void, Error> emit_area_token(const parser::AstNode& node, std::uint32_t i, std::uint8_t cls, bool* emitted);

  Expected<void, Error> emit_union_or_intersect(const parser::AstNode& node);

  /// A union or intersection, inside the memory token Excel 365 puts in
  /// front of it:
  ///   * a cell formula over plain same-sheet references stores the result
  ///     it precomputes: `PtgMemArea` with the rectangles in `rgcb`, or where
  ///     its value is taken (`value_taken`: the root or a value slot),
  ///     `PtgMemErr` when that is an error (#VALUE! for several areas,
  ///     #NULL! for an empty intersection);
  ///   * a cell formula over anything else (a call, a name, another sheet)
  ///     takes `PtgMemFunc`, of the class `PtgMemArea` has there;
  ///   * in a defined-name body, at the root or in a reference-class slot
  ///     (`value_taken`), it takes `PtgMemFunc`.
  /// Other positions and operands stay unwrapped, which Excel also reads.
  Expected<void, Error> emit_reference_operation(const parser::AstNode& node, bool value_taken);

  /// Emits `node` after the memory token just written, then back-fills the
  /// token's trailing `cce` with the byte length of what it covers.
  Expected<void, Error> emit_wrapped(const parser::AstNode& node);

  Expected<void, Error> emit_call(const parser::AstNode& node);

  /// Preserve a prefixed spelling only when workbook collection emitted that
  /// raw candidate; otherwise use the normalized storage name.
  std::string_view callee_record_name(std::string_view raw_name) const;

  /// Emits argument `i` of the call `node`; the spaces before the call's
  /// `)` follow its last argument.
  Expected<void, Error> emit_call_arg(const parser::AstNode& node, std::string_view name, std::uint32_t i);

  /// Emits `PtgAttr` of `kind` with `data` and returns its offset.
  std::size_t emit_attr(PtgAttrKind kind, std::uint16_t data = 0U);

  /// Back-fills a u16 at `at`; fails the encode when `value` does not fit.
  Expected<void, Error> patch_u16(std::size_t at, std::size_t value, const char* what = "jump offset (>65535)");

  /// Encodes a call taking the hidden-name route (see
  /// `io/future_functions.h`): `PtgName(ilbl)` naming the callee, then
  /// the real arguments, then `PtgFuncVar` with the `id == 255` sentinel
  /// and `cparams == arity + 1` (the name-ref counts as an operand).
  /// Verified against a real Excel-365-produced
  /// `xl/worksheets/sheetN.bin` for XLOOKUP / TEXTJOIN / CONCAT / IFS /
  /// SEQUENCE and for the bare-in-OOXML `ISO.CEILING` — see
  /// `ptg_reader.cpp`'s `decode_future_function`, the decoder
  /// counterpart. The hidden name is always `_xlfn.`-prefixed even when
  /// OOXML spells the callee bare, so it is spelled by
  /// `xlsb_hidden_function_name` rather than by the OOXML-facing
  /// `storage_function_name`.
  Expected<void, Error> emit_future_function_call(const parser::AstNode& node, std::string_view name, std::uint8_t cls);

  /// Emits `PtgName` for the hidden `_xlfn.` name of the callee `name`.
  Expected<void, Error> emit_hidden_callee(std::string_view name);

  /// Moves the hidden name at `callee_at` (ending at `args_at`) after the call's first token, as Excel stores it
  /// when one argument is a union behind `PtgMemErr`: inside that span when the union is the first argument
  /// (`union_first`), after a lone number literal ending at `first_end` otherwise; other shapes keep it first.
  Expected<void, Error> place_callee_after_first_token(std::size_t callee_at, std::size_t args_at,
                                                       std::size_t first_end, bool union_first);

  /// Moves the hidden name at `callee_at` (ending at `args_at`) inside the memory token at `args_at`, whose header
  /// is `header` bytes with its `cce` at `cce_offset`, and grows that `cce` to cover it: Excel stores a first
  /// argument's memory token in front of the callee.
  Expected<void, Error> place_callee_in_memory_token(std::size_t callee_at, std::size_t args_at, std::size_t header,
                                                     std::size_t cce_offset);

  /// Encodes the postfix `#` spill operator as a call to the hidden
  /// `_xlfn.ANCHORARRAY` name -- Excel's own file-format spelling (see
  /// `eval/dynamic_array/anchor.h` and the matching OOXML storage form in
  /// `ast_format.cpp`'s `StorageEmitter`). Same shape as
  /// `emit_future_function_call`, inlined because the anchor operand comes
  /// from `as_spill_ref_anchor_expr`/`as_spill_ref`, not a `Call` node's
  /// argument list.
  Expected<void, Error> emit_spill_ref(const parser::AstNode& node, std::uint8_t cls);

  /// Encodes a written `@` as a call to the hidden `_xlfn.SINGLE` name,
  /// as Excel 365 saves `=@A1` (`23 <ilbl> 24 .. 42 02 ff 00`).
  /// In a defined name's body, which is evaluated as an array, the operand
  /// is a reference and the token one where its slot takes one (at
  /// the root: `@Sheet1!$A$1:$A$2` -> 0x3B, 0x22).
  /// `SINGLE(operand)`. In a defined name's body and an array (CSE) formula the operand is a reference and the
  /// result takes the class of its slot: reference where `reference_slot` says the slot takes one, array inside an
  /// array scope, else value.
  Expected<void, Error> emit_implicit_intersection(const parser::AstNode& node, bool reference_slot);

  Expected<void, Error> emit_array(const parser::AstNode& node, std::uint8_t cls);

  const NameOperandHook name_operand_;
  /// The sheet holding the formula, -1 when it has none.
  const std::int32_t host_itab_;
  const ExcelHost host_;
  const std::vector<std::string>& sheet_names_;
  const SheetRangeTable& sheet_ranges_;
  const NameTable& name_table_;
  /// Parenthesis pairs per node, as the formula text prints them
  /// (`parser::collect_parenthesized_nodes`).
  parser::ParenCounts parens_;
  /// True while emitting the operation a memory token covers.
  bool in_memory_token_ = false;
  /// Where the last `PtgMemErr` a union or intersection took starts in `out_`.
  std::optional<std::size_t> mem_err_at_;
  /// Where the next node `emit_node` starts sits; set by its parent.
  Slot next_slot_;
  /// Base cell of `PtgRefN` / `PtgAreaN` offsets, when the formula has one.
  const std::optional<PtgBaseCell> base_;
  /// See `PtgEvaluation`; a legacy formula with nothing to intersect is
  /// encoded as a dynamic-array one.
  PtgEvaluation evaluation_;
  /// A rule or validation formula: LET's bindings and body evaluate as an array (`emit_let`).
  const bool lets_as_array_;
  /// A data-validation formula: a reference's class follows its slot, a list's source included.
  const bool validation_;
  /// A conditional-format or custom-validation formula: a token outside a
  /// reference-class slot is array class where its slot evaluates as an
  /// array (`Slot::array`) and value class elsewhere.
  const bool rule_;
  /// Handed in as `kLegacy`, `kValidation` or `kConditionalFormat` (a cell, data-validation or CF formula), before the
  /// dynamic-array normalisation: a relative whole column or row against the base cell is `PtgAreaN`.
  const bool offset_whole_axes_;
  Shapes shapes_;
  /// The formula's built-ins named as values (`function_value_refs`).
  std::vector<const parser::AstNode*> function_values_;
  /// A cell formula or defined name encoded as Excel 365 types it: calls take
  /// the classes Excel gives them there (`CallClass`), LET / LAMBDA
  /// parameters the class of their slot.
  bool measured_calls_ = false;
  /// A cell formula stored with the dynamic-array mark (`MarkedAsArea`).
  bool marked_ = false;
  /// The next `emit_call`'s slot takes a reference (see `emit_node`).
  bool call_in_reference_slot_ = false;
  /// The next node is an operand of `:`, where a spill reference keeps reference class (`emit_range_tokens`).
  bool range_operand_ = false;
  /// The next `emit_call`'s token class when it is not a reference (`CallClass`).
  std::uint8_t call_class_ = kPtgValueClass;
  /// Inside a conditional format's array operand (see `emit_node`).
  bool in_array_operand_ = false;
  /// The next `emit_call`'s own slot evaluates as an array (`Slot::array`).
  bool call_array_ = false;
  /// The call whose arguments are being emitted sits where an array is evaluated.
  bool call_args_array_ = false;
  /// Written `@` nodes a legacy formula stores as nothing.
  std::vector<const parser::AstNode*> implied_at_;
  /// See `emit()`'s `promote` local. Cleared on the first call.
  bool is_root_ = true;
  const bool promote_root_;
  /// A defined name's body: reference-class root, array scope throughout.
  const bool name_body_;
  /// Source whitespace stored as `PtgAttrSpace` (`SourceWhitespace`).
  const parser::FormulaWhitespace whitespace_;
  std::vector<std::uint8_t> out_;
  /// `rgcb`: the array-constant extra-data area `emit_array` appends to.
  std::vector<std::uint8_t> extra_;
  /// Stack of `(parameter name, ilbl)` pairs currently in scope from an
  /// enclosing `LetBinding` (innermost last). Consulted by
  /// `emit_name_ref` before falling back to `name_table_`.
  std::vector<std::pair<std::string_view, std::uint32_t>> let_scope_;
};

}  // namespace detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PTG_ENCODER_H_
