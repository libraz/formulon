//
// Cell-level value types used by the worksheet storage layer. A worksheet
// owns a row-sparse, column-dense cell store keyed by 0-based row index
// (see `sheet.h`); each cell carries either a literal value or a formula
// string with an associated cached result.
//
// `Cell` is intentionally a plain aggregate: the storage layer in `Sheet`
// owns lifetime, and downstream layers (parser, evaluator, OOXML writer)
// observe cells through pointers handed out by `Sheet::cell_at`.

#ifndef FORMULON_CELL_H_
#define FORMULON_CELL_H_

#include <cstdint>
#include <memory>
#include <string>
#include <utility>
#include <vector>

#include "formula_tree.h"
#include "phonetic.h"
#include "text_run.h"
#include "value.h"

namespace formulon {

/// 0-based cell coordinate within a single sheet.
///
/// `row` is in `[0, 1048576)` and `col` is in `[0, 16384)`, matching the
/// Excel 365 sheet dimensions (1,048,576 rows by 16,384 columns).
struct CellAddress {
  std::uint32_t row;
  std::uint32_t col;

  friend bool operator==(CellAddress a, CellAddress b) noexcept { return a.row == b.row && a.col == b.col; }
  friend bool operator!=(CellAddress a, CellAddress b) noexcept { return !(a == b); }
};

/// The annotation runs of a text cell. Few cells carry any, so a cell holds them behind one pointer.
struct CellTextRuns {
  /// Kana runs from the OOXML `<rPh>` markers attached to the cell's source
  /// `<si>` (SST entry) or `<is>` (inline string).
  ///
  /// Each run keeps the surface-text span it covers, because `PHONETIC`
  /// replaces only the annotated spans and passes the rest of the string
  /// through: a partially annotated cell surfaces kana and original
  /// characters side by side, so the boundaries cannot be flattened away.
  /// `PHONETIC` reads this field directly via the lazy dispatch path, and
  /// the writer emits one `<rPh sb eb>` block per run so the annotation
  /// round-trips unchanged.
  std::vector<PhoneticRun> phonetic;
  /// The text's formatted runs, whose texts joined are the cell's text; empty for a text in one font.
  std::vector<TextRun> format;
};

/// A single cell's persisted state.
///
/// `formula_text` is the raw formula string starting with `=` (empty when
/// the cell holds a literal). `cached_value` is the cell's effective Value:
/// for a literal cell, this *is* the value; for a formula cell, it is the
/// most recently computed result populated by the evaluator.
///
/// Lifetime contract for Text payloads:
///
///   * Values committed via `Sheet::set_cell_cached_value` (the recalc
///     engine's post-evaluation write path) are deep-copied into
///     `cached_text_owned` so the cell's `cached_value.as_text()` view
///     survives across the per-evaluation arena resets the recalc engine
///     performs between cells. Without this re-interning, a Text scalar
///     produced by one cell's formula would dangle the moment the engine
///     reset its bump arena before evaluating the next cell.
///
///   * Values committed via `Sheet::set_cell_value` keep the caller-owns
///     contract: the OOXML reader, for example, points the `string_view` at
///     the workbook-scoped shared string table and that storage outlives
///     the cell. Non-Text writes release `cached_text_owned`; Text writes
///     retain it in case the supplied view borrows the cell's current text.
///
/// `cached_text_owned` is a `unique_ptr<std::string>` rather than a bare
/// `std::string` so the bytes live at a heap-stable address that survives
/// Cell moves. `Sheet`'s row-sparse cell store routinely moves Cells when
/// row vectors grow or the row map rehashes; a bare `std::string` would
/// relocate its inline (SSO) bytes on every such move and dangle the
/// `cached_value`'s internal `string_view`.
struct Cell {
  std::string formula_text;
  Value cached_value = Value::blank();
  /// Backing storage for `cached_value` when it is a Text re-interned by
  /// `Sheet::set_cell_cached_value`. Null when the cached value was never
  /// re-interned (e.g. a Text supplied through `Sheet::set_cell_value`
  /// where the caller-owns contract applies, or any non-Text value). The
  /// pointer is heap-stable so the `cached_value.as_text()` view does not
  /// dangle when the owning Cell is moved by the `Sheet` storage layer.
  std::unique_ptr<std::string> cached_text_owned;
  /// The parsed `formula_text`, when the cell keeps one. Installed only with
  /// the text it was parsed from, and dropped by every other text write, so
  /// it never describes different bytes. Null for value cells.
  std::unique_ptr<FormulaTree> tree;
  /// The annotation runs of the cell's text; null when it carries none.
  std::unique_ptr<CellTextRuns> text_runs;
  /// Index into the workbook's `StylesTable::cell_xfs` describing this
  /// cell's visual format (number-format id, font/fill/border indices,
  /// alignment). `0` is the default xf and is the value Excel writes when
  /// no `s=` attribute is present on the `<c>` element. The OOXML reader
  /// populates this field from the `s=` attribute; the writer emits it
  /// back when non-zero or explicitly assigned. Carried as `std::uint32_t`
  /// for parity with the `cellXfs` index width (Excel allows up to ~65,000
  /// entries; we leave headroom for future widening).
  std::uint32_t xf_index = 0;
  /// The `<phoneticPr>` block attached to the same string item as
  /// `phonetic_runs()`. Meaningful only when that list is non-empty; the
  /// writer emits no element for a cell with no runs. Sits here rather
  /// than beside the runs because it fits the tail padding `xf_index`
  /// leaves, so carrying it costs the cell store nothing.
  PhoneticProperties phonetic_props;
  /// Dynamic-array formula: loaded from the file's array-formula form, set by
  /// `Workbook::set_cell_formula` through `eval::may_produce_spill`.
  bool dynamic_array : 1;
  /// True when a caller or reader explicitly assigned this cell's style,
  /// including an assignment to the default XF (index zero). This keeps an
  /// explicit blank cell distinct from a row-vector gap materialised while
  /// growing storage for a later column.
  bool has_explicit_xf : 1;
  /// OOXML `<c ph="1">` ("Show Phonetic"): the cell displays its furigana.
  /// A display property, so value writes leave it alone.
  bool show_phonetic : 1;
  /// True when `phonetic_props` came from an explicit `<phoneticPr>` element
  /// (or a setter) rather than the all-zero state Excel infers for an absent
  /// one. Reporting only; the writer spells the element out beside any runs.
  bool phonetic_present : 1;
  /// A member of the sheet's shared-formula group covering this cell: set by
  /// the table fill that registered the group, cleared by any later write of
  /// the cell's value or formula. The writer shares only members.
  bool shared_formula_member : 1;
  /// The formula was entered and has not been calculated since: set by a formula write through the workbook's
  /// editing API, cleared by the evaluator committing a result for the cell and by any later write of the cell.
  /// A cut-and-paste move carries it with the formula.
  bool uncalculated_since_entry : 1;
  /// Columns and rows of the legacy array formula (CSE) block anchored at
  /// this cell: the fixed rectangle the formula fills, which it never spills
  /// past. Zero rows for a cell that anchors none. Both fit the tail padding
  /// after the flags.
  std::uint16_t array_block_cols = 0;
  std::uint32_t array_block_rows = 0;

  // The flags above are bit-fields so they share one byte with room to
  // spare; C++17 forbids their default member initializers.
  Cell() noexcept
      : dynamic_array(false),
        has_explicit_xf(false),
        show_phonetic(false),
        phonetic_present(false),
        shared_formula_member(false),
        uncalculated_since_entry(false) {}

  /// Kana annotation of the cell's text; empty when it carries none.
  const std::vector<PhoneticRun>& phonetic_runs() const noexcept {
    static const std::vector<PhoneticRun> kNone;
    return text_runs == nullptr ? kNone : text_runs->phonetic;
  }

  /// Replaces the kana annotation; an empty list removes it.
  void set_phonetic_runs(std::vector<PhoneticRun> runs) { set_runs(&CellTextRuns::phonetic, std::move(runs)); }

  /// Formatted runs of the cell's text; empty for a text in one font.
  const std::vector<TextRun>& format_runs() const noexcept {
    static const std::vector<TextRun> kNone;
    return text_runs == nullptr ? kNone : text_runs->format;
  }

  /// Replaces the formatted runs; an empty list removes them.
  void set_format_runs(std::vector<TextRun> runs) { set_runs(&CellTextRuns::format, std::move(runs)); }

  /// Replaces one list of `text_runs`, which exists only while one of its lists is non-empty.
  template <typename Run>
  void set_runs(std::vector<Run> CellTextRuns::*list, std::vector<Run> runs) {
    if (text_runs == nullptr) {
      if (runs.empty()) {
        return;
      }
      text_runs = std::make_unique<CellTextRuns>();
    }
    (*text_runs).*list = std::move(runs);
    if (text_runs->phonetic.empty() && text_runs->format.empty()) {
      text_runs.reset();
    }
  }
};

/// A stored cell is content when it has a formula or a non-blank value.
inline bool has_cell_content(const Cell& cell) noexcept {
  return !cell.formula_text.empty() || !cell.cached_value.is_blank();
}

}  // namespace formulon

#endif  // FORMULON_CELL_H_
