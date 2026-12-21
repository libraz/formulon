//
// MS-XLSB Ptg (Parse Tag) dispatch table. The XLSB binary formula stream
// is a sequence of single-byte-tagged tokens; this module provides the
// O(log N) lookup that the reader's Ptg decoder uses to branch on each
// tag, plus tiny helpers for decoding the class bits that distinguish
// Reference / Value / Array variants of class-marked Ptgs.
//
// The full enumeration summarises [MS-XLSB] §2.5.97. Class-marked Ptgs
// (the `0x20`/`0x40`/`0x60` trio) collapse into a single `PtgKind` here;
// the `class_from_byte` helper extracts the class so callers do not have
// to duplicate the bit-twiddling per call site.
//
// This file ships only the dispatch table — no Ptg → AST conversion is
// performed here. `ptg_reader.{h,cpp}` consumes this table to build AST
// nodes (decode) and `ptg_writer.{h,cpp}` performs the inverse (encode).

#ifndef FORMULON_IO_XLSB_PTG_H_
#define FORMULON_IO_XLSB_PTG_H_

#include <array>
#include <cstdint>

#include "parser/ast.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Bit layout of the u16 column field in `RgceLoc` / `RgceArea` Ptg data.
/// The low 14 bits carry the zero-based column; the two high bits mark a
/// relative column and row respectively.
inline constexpr std::uint16_t kPtgColumnMask = 0x3FFFU;
/// Low 20 bits of a row field; a relative row offset is stored modulo 2^20.
inline constexpr std::uint32_t kPtgRowMask = (1U << 20) - 1U;
inline constexpr std::uint16_t kPtgColumnRelativeBit = 0x4000U;
inline constexpr std::uint16_t kPtgRowRelativeBit = 0x8000U;

/// Implementation status of a Ptg in the v1.0 reader/writer.
///
///   * `Full`             — round-trips Reader + Writer (Ptg ↔ AST).
///   * `Partial`          — round-trips for part of the token's payload
///                          domain and is rejected for the rest. Both
///                          directions reject the same subset, so a
///                          stream this reader accepts is one this writer
///                          can re-emit; the rejected subset surfaces as
///                          `kIoXlsbUnsupportedPtg` at the point the
///                          payload is examined, not at dispatch.
///   * `PreserveOnly`     — Reader reads opaque bytes, Writer must
///                          re-emit them verbatim (no AST round-trip).
///   * `Unsupported`      — Reader surfaces `#NAME?` + structured-log
///                          diagnostic; Writer never emits.
///
/// Only `Unsupported` is a dispatch-time gate (`decode_ptgs` refuses the
/// token on sight). `Partial` has to be decided from the payload, so it
/// cannot be one.
enum class PtgStatus : std::uint8_t {
  Full = 0,
  PreserveOnly = 1,
  Unsupported = 2,
  Partial = 3,
};

/// The cell a formula's `PtgRefN` / `PtgAreaN` offsets are taken from: the
/// top-left of the bounding box of a conditional format's or data
/// validation's `sqref`, which is also the cell its OOXML text is relative
/// to. 0-based.
struct PtgBaseCell {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
};

/// Class mark carried by class-marked Ptgs (`0x20`/`0x40`/`0x60` trio).
///
/// The class bits live in positions 5..6 of the first byte; they decide
/// how the operand is consumed by the surrounding expression context
/// (e.g. a `PtgRef` inside a `SUM(...)` is value-class because the
/// enclosing function expects a value, while the same `PtgRef` standing
/// alone evaluates to a reference).
enum class PtgClass : std::uint8_t {
  Reference = 0,  ///< `0x20`-marked: passed through as a reference.
  Value = 1,      ///< `0x40`-marked: dereferenced to a scalar value.
  Array = 2,      ///< `0x60`-marked: dereferenced to an array.
};

/// Logical Ptg identity. Class-marked Ptgs collapse the
/// `0x20`/`0x40`/`0x60` trio into a single value; use `class_from_byte`
/// on the raw first byte to recover the class.
///
/// Names mirror the [MS-XLSB] §2.5.97 enumeration. The enum is
/// intentionally opaque w.r.t. the wire byte so callers reach for
/// `PtgInfo::base_byte` rather than bit-twiddling the kind.
enum class PtgKind : std::uint8_t {
  Unknown = 0,

  // ---- Operators (no class mark) ------------------------------------------
  Exp,      ///< 0x01 — shared/array formula reference (si head).
  Tbl,      ///< 0x02 — data-table formula (preserve only).
  Add,      ///< 0x03 — binary `+`.
  Sub,      ///< 0x04 — binary `-`.
  Mul,      ///< 0x05 — `*`.
  Div,      ///< 0x06 — `/`.
  Power,    ///< 0x07 — `^`.
  Concat,   ///< 0x08 — `&`.
  Lt,       ///< 0x09 — `<`.
  Le,       ///< 0x0A — `<=`.
  Eq,       ///< 0x0B — `=`.
  Ge,       ///< 0x0C — `>=`.
  Gt,       ///< 0x0D — `>`.
  Ne,       ///< 0x0E — `<>`.
  Isect,    ///< 0x0F — range intersection (space).
  Union,    ///< 0x10 — range union (`,`).
  Range,    ///< 0x11 — range operator (`:`).
  Uplus,    ///< 0x12 — unary `+`.
  Uminus,   ///< 0x13 — unary `-`.
  Percent,  ///< 0x14 — postfix `%`.
  Paren,    ///< 0x15 — parenthesis.
  MissArg,  ///< 0x16 — omitted argument (e.g. `IF(,x,y)`).
  Str,      ///< 0x17 — string literal.
  ElfLel,   ///< 0x18 — reserved (XLM); unsupported.
  Attr,     ///< 0x19 — function-call attribute (sub-kinded).
  Err,      ///< 0x1C — error literal (`#DIV/0!` …).
  Bool,     ///< 0x1D — TRUE / FALSE.
  Int,      ///< 0x1E — 16-bit unsigned int (0..65535).
  Num,      ///< 0x1F — IEEE 754 double.

  // ---- Class-marked Ptgs (0x20/0x40/0x60 trio collapsed) ------------------
  Array,      ///< 0x20/0x40/0x60 — array literal `{1,2;3,4}`.
  Func,       ///< 0x21/0x41/0x61 — fixed-arity built-in (id + class).
  FuncVar,    ///< 0x22/0x42/0x62 — variable-arity built-in.
  Name,       ///< 0x23/0x43/0x63 — DefinedName reference.
  Ref,        ///< 0x24/0x44/0x64 — single-cell reference.
  Area,       ///< 0x25/0x45/0x65 — range reference.
  MemArea,    ///< 0x26/0x46/0x66 — constant range (union).
  MemErr,     ///< 0x27/0x47/0x67 — error-form MemArea.
  MemNoMem,   ///< 0x28/0x48/0x68 — out-of-mem placeholder (preserve).
  MemFunc,    ///< 0x29/0x49/0x69 — function-returns-range marker.
  RefErr,     ///< 0x2A/0x4A/0x6A — `#REF!`-form Ref.
  AreaErr,    ///< 0x2B/0x4B/0x6B — `#REF!`-form Area.
  RefN,       ///< 0x2C/0x4C/0x6C — relative ref (shared formulas).
  AreaN,      ///< 0x2D/0x4D/0x6D — relative range (shared formulas).
  MemAreaN,   ///< 0x2E/0x4E/0x6E — relative MemArea.
  MemNoMemN,  ///< 0x2F/0x4F/0x6F — reserved (preserve).
  NameX,      ///< 0x39/0x59/0x79 — external-book DefinedName.
  Ref3d,      ///< 0x3A/0x5A/0x7A — 3D single-cell reference.
  Area3d,     ///< 0x3B/0x5B/0x7B — 3D range reference.
  RefErr3d,   ///< 0x3C/0x5C/0x7C — `#REF!`-form 3D ref.
  AreaErr3d,  ///< 0x3D/0x5D/0x7D — `#REF!`-form 3D area.

  // ---- Extension Ptgs (0xE0..0xFF) ----------------------------------------
  FuncCE,    ///< 0xE0 — reserved; unsupported.
  FuncVar2,  ///< 0xE1 — reserved; unsupported.
  IfError,   ///< 0xEA — IFERROR optimisation marker (transparent).
};

/// PtgAttr (0x19) sub-kind. Stored as a separate byte after the 0x19
/// dispatch byte. Values come from [MS-XLSB] §2.5.97.46 (PtgAttr).
enum class PtgAttrKind : std::uint8_t {
  Semi = 0x01,       ///< Volatile marker (`SEMI`).
  If = 0x02,         ///< IF branch offset.
  Choose = 0x04,     ///< CHOOSE jump table.
  Goto = 0x08,       ///< Unconditional jump.
  Sum = 0x10,        ///< Unary SUM optimisation.
  Baxcel = 0x20,     ///< Baseline reference (preserve).
  Space = 0x40,      ///< Inter-token whitespace (round-trip).
  SpaceSemi = 0x41,  ///< Whitespace + volatile.
  IfError = 0x80,    ///< IFERROR branch offset.
};

/// First byte of the Ptgs the encoder and the link-part codecs write, as the
/// Reference-class (or unclassed) value; a Value / Array variant adds the
/// class bits.
inline constexpr std::uint8_t kPtgAdd = 0x03;
inline constexpr std::uint8_t kPtgSub = 0x04;
inline constexpr std::uint8_t kPtgMul = 0x05;
inline constexpr std::uint8_t kPtgDiv = 0x06;
inline constexpr std::uint8_t kPtgPower = 0x07;
inline constexpr std::uint8_t kPtgConcat = 0x08;
inline constexpr std::uint8_t kPtgLt = 0x09;
inline constexpr std::uint8_t kPtgLe = 0x0A;
inline constexpr std::uint8_t kPtgEq = 0x0B;
inline constexpr std::uint8_t kPtgGe = 0x0C;
inline constexpr std::uint8_t kPtgGt = 0x0D;
inline constexpr std::uint8_t kPtgNe = 0x0E;
inline constexpr std::uint8_t kPtgIsect = 0x0F;
inline constexpr std::uint8_t kPtgUnion = 0x10;
inline constexpr std::uint8_t kPtgRange = 0x11;
inline constexpr std::uint8_t kPtgUplus = 0x12;
inline constexpr std::uint8_t kPtgUminus = 0x13;
inline constexpr std::uint8_t kPtgPercent = 0x14;
inline constexpr std::uint8_t kPtgParen = 0x15;
inline constexpr std::uint8_t kPtgMissArg = 0x16;
inline constexpr std::uint8_t kPtgStr = 0x17;
/// `PtgSxName` (pivot-cache formula name operand): 0x18, 0x1D, then a u32 name index.
inline constexpr std::uint8_t kPtgSxName = 0x18;
inline constexpr std::uint8_t kEptgSxName = 0x1D;
inline constexpr std::uint8_t kPtgAttr = 0x19;
inline constexpr std::uint8_t kPtgErr = 0x1C;
inline constexpr std::uint8_t kPtgBool = 0x1D;
inline constexpr std::uint8_t kPtgInt = 0x1E;
inline constexpr std::uint8_t kPtgNum = 0x1F;
inline constexpr std::uint8_t kPtgArray = 0x20;
inline constexpr std::uint8_t kPtgFunc = 0x21;
inline constexpr std::uint8_t kPtgFuncVar = 0x22;
/// `PtgFuncVar` function id marking a future function: the callee is the
/// name operand pushed first, not a classic table entry.
inline constexpr std::uint16_t kFutureFunctionId = 255;
inline constexpr std::uint8_t kPtgName = 0x23;
inline constexpr std::uint8_t kPtgRef = 0x24;
inline constexpr std::uint8_t kPtgArea = 0x25;
inline constexpr std::uint8_t kPtgMemArea = 0x26;
inline constexpr std::uint8_t kPtgMemErr = 0x27;
inline constexpr std::uint8_t kPtgMemFunc = 0x29;
inline constexpr std::uint8_t kPtgRefErr = 0x2A;
inline constexpr std::uint8_t kPtgRefN = 0x2C;
inline constexpr std::uint8_t kPtgAreaN = 0x2D;
inline constexpr std::uint8_t kPtgNameX = 0x39;
inline constexpr std::uint8_t kPtgRef3d = 0x3A;
inline constexpr std::uint8_t kPtgArea3d = 0x3B;
inline constexpr std::uint8_t kPtgRefErr3d = 0x3C;

/// A binary operator and the Ptg that stands for it.
struct BinOpPtg {
  parser::BinOp op;
  PtgKind kind;
  std::uint8_t byte;
};

inline constexpr std::array<BinOpPtg, 12> kBinOpPtgs = {{
    {parser::BinOp::Add, PtgKind::Add, kPtgAdd},
    {parser::BinOp::Sub, PtgKind::Sub, kPtgSub},
    {parser::BinOp::Mul, PtgKind::Mul, kPtgMul},
    {parser::BinOp::Div, PtgKind::Div, kPtgDiv},
    {parser::BinOp::Pow, PtgKind::Power, kPtgPower},
    {parser::BinOp::Concat, PtgKind::Concat, kPtgConcat},
    {parser::BinOp::Lt, PtgKind::Lt, kPtgLt},
    {parser::BinOp::LtEq, PtgKind::Le, kPtgLe},
    {parser::BinOp::Eq, PtgKind::Eq, kPtgEq},
    {parser::BinOp::GtEq, PtgKind::Ge, kPtgGe},
    {parser::BinOp::Gt, PtgKind::Gt, kPtgGt},
    {parser::BinOp::NotEq, PtgKind::Ne, kPtgNe},
}};

/// The operator `kind` decodes to; `Add` for a kind that is no binary operator.
inline constexpr parser::BinOp binop_of_ptg(PtgKind kind) noexcept {
  for (const BinOpPtg& row : kBinOpPtgs) {
    if (row.kind == kind) {
      return row.op;
    }
  }
  return parser::BinOp::Add;
}

/// The Reference-class Ptg byte of `op`.
inline constexpr std::uint8_t ptg_of_binop(parser::BinOp op) noexcept {
  for (const BinOpPtg& row : kBinOpPtgs) {
    if (row.op == op) {
      return row.byte;
    }
  }
  return kPtgAdd;
}

/// `PtgAttrSpace` whitespace types ([MS-XLSB] PtgAttrSpaceType) the reader
/// and writer carry. The attr precedes the token it applies to.
inline constexpr std::uint8_t kPtgSpaceSpaces = 0x00;                ///< Spaces before the next token.
inline constexpr std::uint8_t kPtgSpaceLineFeeds = 0x01;             ///< Line breaks (`\n`) before the next token.
inline constexpr std::uint8_t kPtgSpaceBeforeOpen = 0x02;            ///< Spaces before an open parenthesis.
inline constexpr std::uint8_t kPtgSpaceBeforeClose = 0x04;           ///< Spaces before a close parenthesis.
inline constexpr std::uint8_t kPtgSpaceLineFeedsBeforeClose = 0x05;  ///< Line breaks before a close parenthesis.

/// One row of the dispatch table.
///
///   * `kind`       — logical Ptg identity (class-marked variants
///                    collapse to one entry, indexed by the
///                    Reference-class first byte).
///   * `base_byte`  — the Reference-class (or unclassed) first byte; the
///                    wire byte for the Value / Array variants is
///                    `base_byte | 0x20` and `base_byte | 0x40`
///                    respectively.
///   * `name`       — short symbolic name for diagnostics (e.g. `"Ref"`).
///                    The pointer references a static string literal
///                    with program lifetime.
///   * `status`     — v1.0 implementation status (see `PtgStatus`).
struct PtgInfo {
  PtgKind kind;
  std::uint8_t base_byte;
  const char* name;
  PtgStatus status;
};

/// Number of rows in the dispatch table. Exposed for tests so they can
/// assert the table is sorted without hard-coding the count.
inline constexpr std::size_t kPtgInfoCount = 51;

/// The full Ptg dispatch table, sorted ascending by `base_byte` for
/// O(log N) binary-search lookup. Defined `constexpr` in the header so
/// the static-assert that the table is sorted can run at compile time
/// from the implementation TU.
inline constexpr std::array<PtgInfo, kPtgInfoCount> kPtgInfoTable = {{
    // ---- Operators (no class mark) -----------------------------------------
    // `Exp` (shared/array-formula shell): the reader does not decode this
    // token directly -- `decode_ptgs` has no `PtgKind::Exp` case. The
    // token is handled a layer up instead: `sheet_reader.cpp` recognises a bare
    // `PtgExp` stream as the placeholder it is and leaves the cell without
    // a formula, while `DecodeSheetBin`'s `BrtArrFmla` handling supplies
    // the array / dynamic-array formula's real tokens out-of-band and
    // registers the spill, and `BrtShrFmla` those of a shared formula's
    // members. Because the shell is the expected encoding and
    // not a decode failure, it is neither logged nor counted as an
    // undecoded formula; a shell whose owning record the reader does not
    // model is reported through that record's own disposition.
    {PtgKind::Exp, 0x01, "Exp", PtgStatus::Unsupported},
    {PtgKind::Tbl, 0x02, "Tbl", PtgStatus::Unsupported},
    {PtgKind::Add, 0x03, "Add", PtgStatus::Full},
    {PtgKind::Sub, 0x04, "Sub", PtgStatus::Full},
    {PtgKind::Mul, 0x05, "Mul", PtgStatus::Full},
    {PtgKind::Div, 0x06, "Div", PtgStatus::Full},
    {PtgKind::Power, 0x07, "Power", PtgStatus::Full},
    {PtgKind::Concat, 0x08, "Concat", PtgStatus::Full},
    {PtgKind::Lt, 0x09, "Lt", PtgStatus::Full},
    {PtgKind::Le, 0x0A, "Le", PtgStatus::Full},
    {PtgKind::Eq, 0x0B, "Eq", PtgStatus::Full},
    {PtgKind::Ge, 0x0C, "Ge", PtgStatus::Full},
    {PtgKind::Gt, 0x0D, "Gt", PtgStatus::Full},
    {PtgKind::Ne, 0x0E, "Ne", PtgStatus::Full},
    {PtgKind::Isect, 0x0F, "Isect", PtgStatus::Full},
    {PtgKind::Union, 0x10, "Union", PtgStatus::Full},
    {PtgKind::Range, 0x11, "Range", PtgStatus::Full},
    {PtgKind::Uplus, 0x12, "Uplus", PtgStatus::Full},
    {PtgKind::Uminus, 0x13, "Uminus", PtgStatus::Full},
    {PtgKind::Percent, 0x14, "Percent", PtgStatus::Full},
    // PtgParen is semantically transparent. The reader consumes it after
    // confirming an operand exists; the canonical writer represents the
    // same grouping through AST precedence and need not emit it again.
    {PtgKind::Paren, 0x15, "Paren", PtgStatus::Full},
    {PtgKind::MissArg, 0x16, "MissArg", PtgStatus::Full},
    {PtgKind::Str, 0x17, "Str", PtgStatus::Full},
    {PtgKind::ElfLel, 0x18, "ElfLel", PtgStatus::Unsupported},
    // `decode_ptgs` handles every `PtgAttr` sub-kind. The writer emits
    // Semi, If, Choose, Goto, IfError and Sum where Excel does, and
    // `PtgAttrSpace` for the whitespace the formula text carries in the
    // positions `decode_ptgs` documents.
    {PtgKind::Attr, 0x19, "Attr", PtgStatus::Full},
    {PtgKind::Err, 0x1C, "Err", PtgStatus::Full},
    {PtgKind::Bool, 0x1D, "Bool", PtgStatus::Full},
    {PtgKind::Int, 0x1E, "Int", PtgStatus::Full},
    {PtgKind::Num, 0x1F, "Num", PtgStatus::Full},

    // ---- Class-marked Ptgs (Reference-class base bytes 0x20..0x3D) --------
    // `Array` (inline array constant): every element kind Excel stores,
    // number, text, boolean and error, round-trips (tags 0, 1, 2, 4).
    {PtgKind::Array, 0x20, "Array", PtgStatus::Full},
    {PtgKind::Func, 0x21, "Func", PtgStatus::Full},
    {PtgKind::FuncVar, 0x22, "FuncVar", PtgStatus::Full},
    {PtgKind::Name, 0x23, "Name", PtgStatus::Full},
    {PtgKind::Ref, 0x24, "Ref", PtgStatus::Full},
    {PtgKind::Area, 0x25, "Area", PtgStatus::Full},
    // Mem Ptgs are reader-only metadata around their following
    // binary-reference expression. The decoder consumes their payload (and
    // PtgMemArea's RgbExtra entry) then preserves the expression itself;
    // the writer canonicalizes the AST without emitting a cache marker.
    {PtgKind::MemArea, 0x26, "MemArea", PtgStatus::Full},
    {PtgKind::MemErr, 0x27, "MemErr", PtgStatus::Full},
    {PtgKind::MemNoMem, 0x28, "MemNoMem", PtgStatus::Full},
    {PtgKind::MemFunc, 0x29, "MemFunc", PtgStatus::Full},
    // `RefErr` / `AreaErr` / `RefErr3d` / `AreaErr3d`: the reader decodes
    // all four to a `#REF!` `ErrorLiteral`; the 3d forms keep the sheet
    // their XTI names (`Sheet3!#REF!`, or `#REF!#REF!` for itab -1). In a
    // formula without a base cell evaluated as dynamic-array, the writer
    // emits a bare `#REF!` as `RefErr` and a sheet-qualified one as
    // `RefErr3d` (slot class, zero payload), else `PtgErr` (0x1C); it never
    // emits `AreaErr` / `AreaErr3d`.
    {PtgKind::RefErr, 0x2A, "RefErr", PtgStatus::Full},
    {PtgKind::AreaErr, 0x2B, "AreaErr", PtgStatus::Full},
    // Offsets from the formula's base cell (`PtgBaseCell`); read and written
    // only where the caller supplies one (conditional-format and
    // data-validation formulas), refused elsewhere.
    {PtgKind::RefN, 0x2C, "RefN", PtgStatus::Full},
    {PtgKind::AreaN, 0x2D, "AreaN", PtgStatus::Full},
    {PtgKind::MemAreaN, 0x2E, "MemAreaN", PtgStatus::Unsupported},
    {PtgKind::MemNoMemN, 0x2F, "MemNoMemN", PtgStatus::Unsupported},
    // Decoded into an `ExternalRef` when the supporting workbook's own
    // name table is available, and refused otherwise; the encoder has no
    // supporting-book table to write one back into, so the round-trip is
    // read-only. `Partial` rather than `Unsupported` because the
    // dispatch-time gate must let the token through to be decoded.
    {PtgKind::NameX, 0x39, "NameX", PtgStatus::Partial},
    {PtgKind::Ref3d, 0x3A, "Ref3d", PtgStatus::Full},
    {PtgKind::Area3d, 0x3B, "Area3d", PtgStatus::Full},
    {PtgKind::RefErr3d, 0x3C, "RefErr3d", PtgStatus::Full},
    {PtgKind::AreaErr3d, 0x3D, "AreaErr3d", PtgStatus::Full},

    // ---- Extension Ptgs (0xE0..0xFF) ---------------------------------------
    {PtgKind::IfError, 0xEA, "IfError", PtgStatus::Full},
}};

/// Returns the table row whose `base_byte` matches the class-stripped
/// first byte of the wire token, or `nullptr` when no row matches. The
/// caller is responsible for handing in the *reference-class* base byte
/// (i.e. for class-marked Ptgs, `first_byte & ~0x60`); use
/// `lookup_ptg_from_wire` if the raw wire byte is what's available.
const PtgInfo* lookup_ptg(std::uint8_t base_byte);

/// Convenience over `lookup_ptg` that also handles the class-marked
/// trio (0x20/0x40/0x60) by stripping the class bits before lookup.
/// Bytes outside the table return `nullptr`.
const PtgInfo* lookup_ptg_from_wire(std::uint8_t first_byte);

/// Returns the class encoded in the upper bits of the wire byte for a
/// class-marked Ptg. Caller is responsible for ensuring the byte
/// corresponds to a class-marked Ptg (`is_class_marked` returns true);
/// for unclassed bytes this still returns `Reference` (0x00 class bits)
/// which is a harmless default.
PtgClass class_from_byte(std::uint8_t first_byte);

/// Whether the Ptg kind is class-marked (i.e. its wire byte has variants
/// at `+0x00` / `+0x20` / `+0x40` / `+0x60`).
bool is_class_marked(PtgKind kind);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PTG_H_
