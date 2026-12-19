//
// `Reference` is the parser's structural representation of an A1-style cell
// reference. It is shared by every node kind that needs to talk about a cell
// or a range endpoint: `NodeKind::Ref`, `NodeKind::SpillRef`, the cell tail of
// `NodeKind::Ref3D`, and the two endpoints of `NodeKind::RangeOp`.
//
// The structure is layout-flat (no heap, no destructors) so it can live
// directly inside an `AstNode` payload. String views point into arena-interned
// storage owned by the producing parser; callers must keep that arena alive
// for as long as the reference is used.

#ifndef FORMULON_PARSER_REFERENCE_H_
#define FORMULON_PARSER_REFERENCE_H_

#include <cstdint>
#include <string>
#include <string_view>

namespace formulon {

struct LocaleFacts;

namespace parser {

/// Structural A1-style cell reference.
///
/// All fields are populated by the parser; the AST factories merely copy the
/// value verbatim. `col` and `row` are 0-based to match Excel's internal
/// model (column A == 0, row 1 == 0). The `*_abs` flags carry the dollar-sign
/// markers needed for round-trip serialisation.
///
/// `sheet` is empty when the reference is local to the formula's owning
/// sheet. `sheet_quoted` is a hint for round-trip formatting only: it is set
/// to `true` when the original source spelled the sheet name in single quotes
/// (typically because the name contained spaces or other punctuation).
///
/// Whole-column (`A:A`) and whole-row (`1:1`) references are encoded by
/// setting `is_full_col` or `is_full_row`. When `is_full_col` is true the
/// `row`/`row_abs` fields are meaningless and `format_a1` emits `<col>:<col>`;
/// when `is_full_row` is true the `col`/`col_abs` fields are meaningless and
/// `format_a1` emits `<row>:<row>`. The two flags must never both be true.
struct Reference {
  /// Sheet qualifier without surrounding quotes; empty when absent.
  std::string_view sheet;
  /// Round-trip hint: true if the source spelled the sheet name in quotes.
  bool sheet_quoted = false;
  /// 0-based column index. Excel's last column XFD == 16383.
  std::uint32_t col = 0;
  /// 0-based row index. Excel's last row 1048576 == 1048575.
  std::uint32_t row = 0;
  /// True if the column was prefixed with `$`.
  bool col_abs = false;
  /// True if the row was prefixed with `$`.
  bool row_abs = false;
  /// True iff this reference covers an entire column (e.g. `A:A`).
  bool is_full_col = false;
  /// True iff this reference covers an entire row (e.g. `1:1`).
  bool is_full_row = false;
};

/// Formats `r` as canonical A1 syntax.
///
/// Examples: `A1`, `$A$1`, `Sheet1!A1`, `'Sheet 1'!$A$1`. The sheet name is
/// wrapped in single quotes iff `r.sheet_quoted` is true or
/// `local_sheet_needs_quoting_a1` holds; any embedded single quotes are
/// doubled per Excel's escaping convention.
std::string format_a1(const Reference& r);

/// Appends `format_a1(r)` to `out`.
void append_a1(const Reference& r, std::string& out);

/// `r` without its sheet qualifier.
inline Reference without_sheet(Reference r) {
  r.sheet = {};
  r.sheet_quoted = false;
  return r;
}

/// True iff `lhs` and `rhs`, the two halves of a whole-column or whole-row
/// token (`A:C`, `1:3`), name one axis index with the same anchoring, so the
/// token is the single whole-axis `Reference` (`A:A`, `$1:$1`). `$A:A`
/// keeps both halves: each endpoint moves on its own under a relative copy.
bool whole_axis_pair_is_single(const Reference& lhs, const Reference& rhs) noexcept;

/// True iff `name` is a cell inside the A1 grid (`A1`..`XFD1048576`, any
/// letter case, no `$`): the tokenizer reads such a run as a cell reference.
/// Zero padding counts (`A01` is row 1); `XFE1` and `A0` are ordinary names.
bool is_a1_cell_shaped(std::string_view name) noexcept;

/// True iff `name` on its own is a bare column token: one to three ASCII
/// letters naming a column inside the grid (`A`..`XFD`, any letter case).
bool is_a1_column_shaped(std::string_view name) noexcept;

/// Returns true iff the local sheet `name` must be wrapped in single quotes
/// when written into an A1 reference: names leaving the bare qualifier run
/// (ASCII letters, digits, `.`, `_` and non-ASCII characters other than
/// U+3000 and U+FEFF), names opening with a digit or `.`, TRUE / FALSE, names shaped like an
/// A1 cell inside the grid, and names shaped like an R1C1 reference (`R`,
/// `C`, `R2`, `C3`, `R2C3`, `RC3`, `R2C`, `RC`, and `R2K3` in every locale).
bool local_sheet_needs_quoting_a1(std::string_view name) noexcept;

/// The quoting rule of a sheet name that a display producer (ADDRESS) writes
/// under the active locale. Unlike the stored-formula rule, which stays
/// English: U+3000 leaves the bare run only in double-byte locales, TRUE /
/// FALSE count only where the locale's boolean names are English, the
/// locale's own boolean names and R1C1 letters (`Z`, `S`, `ZS`, `L1C1`)
/// count only in that locale, and `RC` stays bare where the row letter is
/// `R` and the column letter is not `C`.
bool local_sheet_needs_quoting_display(std::string_view name, const LocaleFacts& facts) noexcept;

/// `local_sheet_needs_quoting_a1` for another book's sheet shown without its
/// brackets: `?` stays bare (`Sheet?!A1`), as in the bracketed form.
bool unbracketed_external_needs_quoting(std::string_view name) noexcept;

/// The R1C1 counterpart of `local_sheet_needs_quoting_a1`: the same rule
/// minus the A1 cell shape, which is no reference in R1C1 notation (`S2`,
/// `A1` and `XFE1` print bare).
bool local_sheet_needs_quoting_r1c1(std::string_view name) noexcept;

/// The R1C1 quoting rule of a sheet name that a localized R1C1 display
/// writes: `local_sheet_needs_quoting_r1c1` plus the shapes of the locale's
/// own R1C1 letters (`S2` and `Z1S1` in de, `F1C1` in es), which read as
/// references there.
bool local_sheet_needs_quoting_r1c1_display(std::string_view name, const LocaleFacts& facts) noexcept;

/// True iff the book part of a cross-workbook qualifier (the text between
/// `[` and `]`, or the file name of a book-scope name) contains a byte
/// outside the bare run: ASCII letters, digits, `.`, `_` and non-ASCII
/// characters other than U+3000 and U+FEFF.
bool external_book_needs_quoting(std::string_view book) noexcept;

/// `external_book_needs_quoting` plus a leading digit or `.`: the rule for this
/// workbook's own file name in front of a name (`'1Book.xlsx'!Name`). An
/// external book's name in the same position stays bare (`1Book.xlsx!Name`).
bool self_book_name_needs_quoting(std::string_view book) noexcept;

/// True iff the sheet part of a cross-workbook qualifier opens with a digit or `.`
/// or contains a byte outside the bare run, which here admits `?`
/// (`[1]Sheet?!A1`). Unlike a local sheet, a cell-, R1C1- or bool-shaped name
/// stays bare (`[Book.xlsx]S2!A1`).
bool external_sheet_needs_quoting(std::string_view sheet) noexcept;

/// `external_sheet_needs_quoting` as shown under the active locale, the rule
/// CELL("address") prints its qualifier by: U+3000 leaves the bare run only
/// in double-byte locales.
bool external_sheet_needs_quoting_display(std::string_view sheet, const LocaleFacts& facts) noexcept;

}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_REFERENCE_H_
