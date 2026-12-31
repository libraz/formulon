//
// Workbook sheet model. A `Sheet` owns a display name and a sparse cell
// store keyed by 0-based row index. Excel sheets reach 1,048,576 rows by
// 16,384 columns but are overwhelmingly sparse, so a hash map of rows holds
// only populated rows and each row holds only its written columns, in
// sorted arrays that keep in-order row iteration (e.g. `SUM(A1:A100)` or
// OOXML row serialisation) cheap and cache-friendly.
//
// Sheets also own dynamic-array spill regions: when a formula returns a
// `Value::Array` it spills into adjacent cells (the formula owns the anchor;
// the rest are "phantoms"). Spill regions live on the sheet, are heap-owned
// (outliving the per-evaluation arena), and are eagerly invalidated when an
// underlying cell mutates. See `SpillRegion` and the `*_spill` member
// functions below for the full contract.

#ifndef FORMULON_SHEET_H_
#define FORMULON_SHEET_H_

#include <algorithm>
#include <array>
#include <atomic>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <iterator>
#include <limits>
#include <memory>
#include <mutex>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "cell.h"
#include "data_table.h"
#include "merge_range.h"
#include "row_cells.h"
#include "sheet_layout.h"
#include "sheet_metadata.h"
#include "sheet_passthrough.h"
#include "sheet_view.h"
#include "text_run.h"
#include "threaded_comment.h"
#include "unknown_relationship.h"
#include "utils/a1_ref.h"
#include "utils/runtime_id.h"
#include "value.h"

namespace formulon {

class Arena;

namespace parser {
class AstNode;
}  // namespace parser

/// The sheet type a workbook's `<sheet>` entry points at. Opaque sheets are
/// classified by their workbook-relationship type; every other sheet is a
/// worksheet.
enum class SheetKind : std::uint8_t {
  kWorksheet = 0,
  kChartsheet = 1,
  kDialogsheet = 2,
  kMacrosheet = 3,  ///< Excel 4.0 macro sheet, international or not.
  kOther = 4,       ///< Any other opaque sheet type.
};

namespace cf {
struct ConditionalFormat;
}  // namespace cf

namespace pivot {
class PivotTable;
}  // namespace pivot

// Private spill-table type defined in sheet.cpp. Only the unique_ptr<>
// declared in `Sheet` needs to know it exists.
struct SpillTable;

/// A counter that mutators bump under a lock and observers read without one.
///
/// `std::atomic` alone would do, except that it is neither copyable nor
/// movable, and `Sheet`'s move members are defaulted on purpose so a member
/// added later cannot be forgotten by a hand-written list. Moving a sheet
/// concurrently with a read is already undefined, so the move members here
/// are plain relaxed transfers.
class EnumerationRevision {
 public:
  EnumerationRevision() = default;
  EnumerationRevision(EnumerationRevision&& other) noexcept : value_(other.get()) {}
  /// A copy starts a fresh enumeration history at zero.
  EnumerationRevision(const EnumerationRevision&) noexcept {}
  EnumerationRevision& operator=(EnumerationRevision&& other) noexcept {
    value_.store(other.get(), std::memory_order_relaxed);
    return *this;
  }

  std::uint64_t get() const noexcept { return value_.load(std::memory_order_relaxed); }
  void bump() noexcept { value_.fetch_add(1U, std::memory_order_relaxed); }

 private:
  std::atomic<std::uint64_t> value_{0};
};

/// Name mentions of a sheet's formula cells (`Sheet::formula_cells_mentioning`): postings keyed
/// `(row << 32) | col` under the narrow fold and the wide key that `sheet_names::write_collides` compares.
struct FormulaMentionIndex {
  std::unordered_map<std::string, std::vector<std::uint64_t>> fold;
  std::unordered_map<std::string, std::vector<std::uint64_t>> wide;
  // Formula cells that did not parse when indexed.
  std::vector<std::uint64_t> unparsed;
  // Cells to index before the next lookup, and the count queued since the index was built.
  std::vector<std::uint64_t> pending;
  std::size_t requeued = 0;
};

/// Sheet members whose copy is not a plain member-wise copy. Each one carries
/// its copy rule, so `Sheet`'s defaulted copy constructor stays correct when
/// a member is added.
namespace sheet_copy {

/// Row store; a copy re-clones every cell (see `clone_cell` in sheet_clone.cpp) and
/// copies every style run.
struct RowStore : std::unordered_map<std::uint32_t, RowCells> {
  RowStore() = default;
  RowStore(const RowStore& other);
  RowStore(RowStore&&) noexcept = default;
  RowStore& operator=(RowStore&&) noexcept = default;
};

/// The sheet lock and the pooled recalc layer whose caller holds it, if any.
struct SheetLockState {
  std::mutex mutex;
  /// Written only by the thread holding `mutex` for a layer (`Sheet::hold_for_layer`).
  std::atomic<const void*> layer{nullptr};
};

/// The sheet lock; a copy gets its own, unheld.
struct FreshMutex : std::unique_ptr<SheetLockState> {
  FreshMutex() : std::unique_ptr<SheetLockState>(std::make_unique<SheetLockState>()) {}
  FreshMutex(const FreshMutex&) : FreshMutex() {}
  FreshMutex(FreshMutex&&) noexcept = default;
  FreshMutex& operator=(FreshMutex&&) noexcept = default;
};

/// A count mutators change under a lock and observers read without one; a
/// copy keeps the value, as the record it counts is copied with it.
class GuardedCount {
 public:
  GuardedCount() = default;
  GuardedCount(const GuardedCount& other) noexcept : value_(other.get()) {}
  GuardedCount(GuardedCount&& other) noexcept : value_(other.get()) {}
  GuardedCount& operator=(GuardedCount&& other) noexcept {
    value_.store(other.get(), std::memory_order_relaxed);
    return *this;
  }

  std::uint32_t get() const noexcept { return value_.load(std::memory_order_relaxed); }
  void set(std::size_t value) noexcept { value_.store(static_cast<std::uint32_t>(value), std::memory_order_relaxed); }

 private:
  std::atomic<std::uint32_t> value_{0};
};

/// Lazily built spill table; a copy starts without one (the next recalc rebuilds it).
struct SpillTablePtr : std::unique_ptr<SpillTable> {
  SpillTablePtr() = default;
  SpillTablePtr(const SpillTablePtr&) noexcept;
  SpillTablePtr(SpillTablePtr&&) noexcept = default;
  SpillTablePtr& operator=(SpillTablePtr&&) noexcept = default;
  using std::unique_ptr<SpillTable>::operator=;
};

/// Lazily built name-mention index; a copy starts without one (the next lookup builds it).
struct MentionIndexPtr : std::unique_ptr<FormulaMentionIndex> {
  MentionIndexPtr() = default;
  MentionIndexPtr(const MentionIndexPtr&) noexcept;
  MentionIndexPtr(MentionIndexPtr&&) noexcept = default;
  MentionIndexPtr& operator=(MentionIndexPtr&&) noexcept = default;
  using std::unique_ptr<FormulaMentionIndex>::operator=;
};

/// Pivot tables; a copy clones each one without its cached result.
struct PivotList : std::vector<std::unique_ptr<pivot::PivotTable>> {
  PivotList() = default;
  PivotList(const PivotList& other);
  PivotList(PivotList&&) noexcept = default;
  PivotList& operator=(PivotList&&) noexcept = default;
};

}  // namespace sheet_copy

namespace sheet_lock {
/// The pooled recalc layer this thread evaluates in, or null (`Sheet::PooledLayerScope`).
inline thread_local const void* g_layer = nullptr;
}  // namespace sheet_lock

/// Cells a save may write as one `.xlsx` shared formula. `ref` moves and
/// stretches with row and column edits like any range and is kept when cells
/// leave the group. Only the cells marked `Cell::shared_formula_member` belong
/// to it: the first of them in row order is the master, and the writer shares
/// a member whose formula is the master's moved to its cell, writing every
/// other cell individually.
struct SharedFormulaGroup {
  MergeRange ref;
};

/// One key of an `OpaqueRichValue`: its declaration in the value's structure
/// and the value's text for it.
struct OpaqueRichValueKey {
  std::string name;   ///< `<k n>`
  std::string type;   ///< `<k t>`, empty when absent
  std::string style;  ///< `<k s>` (an index into the retained rich styles), empty when absent
  std::string value;  ///< the `<v>` text; unused for a `_rvRel:` key
  /// For a `_rvRel:` key, the package path its relationship targets and that
  /// relationship's type; the saved index is assigned when the book is written.
  std::string rel_target;
  std::string rel_type;
};

/// A rich value read from a file whose kind the engine does not model (an
/// in-cell picture, a linked data type), kept so a save writes it back.
struct OpaqueRichValue {
  std::string structure_type;  ///< `<s t>`
  std::vector<OpaqueRichValueKey> keys;
  /// Non-zero in a book whose rich-value parts are kept verbatim: the cell's
  /// 1-based value-metadata entry in those parts, with no structure or keys.
  std::uint32_t verbatim_vm = 0;
};

bool operator==(const OpaqueRichValueKey& a, const OpaqueRichValueKey& b) noexcept;
bool operator==(const OpaqueRichValue& a, const OpaqueRichValue& b) noexcept;

/// The opaque rich value a cell carries.
struct CellRichValue {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  OpaqueRichValue value;
};

/// A single worksheet inside a `Workbook`.
///
/// Owns the worksheet's display name and its cell store. The cell store is
/// an `unordered_map<row, RowCells>`; each `RowCells` holds that row's cells
/// with content and, as style runs, its blank columns with their own format.
/// Rows that have never been touched are absent from the map, so memory
/// follows the content and the run count, not the formatted area.
class Sheet {
 public:
  /// Excel 365 maximum row count (rows are addressable as 0..kMaxRows-1).
  // @limit: excel
  static constexpr std::uint32_t kMaxRows = a1::kMaxRows;

  /// Excel 365 maximum column count (columns are addressable as
  /// 0..kMaxCols-1, mapping to A..XFD).
  // @limit: excel
  static constexpr std::uint32_t kMaxCols = a1::kMaxCols;

  /// Inclusive bounding box of populated coordinates returned by
  /// `populated_extent`. The fields are copies; no sheet storage is exposed
  /// and the sheet lock may be released before the caller consumes them.
  struct PopulatedExtent {
    std::uint32_t first_row = 0;
    std::uint32_t first_col = 0;
    std::uint32_t last_row = 0;
    std::uint32_t last_col = 0;
  };

  /// A cell's formula text and effective value, copied out of storage by
  /// `read_formula_cell` while the sheet lock was held.
  ///
  /// Everything the reader needs is owned by this object, so no `Cell`
  /// reference outlives the lock and a concurrent writer may replace the
  /// cell's formula, its `cached_value`, or its `cached_text_owned`
  /// allocation without invalidating what the reader already holds.
  class CellRead {
   public:
    CellRead() = default;

    // Neither copyable nor movable: `value()` and `formula_text()` hand
    // out views into this object's own buffers, and a small-string
    // payload relocates with the object. Fill one through
    // `read_formula_cell` and read it where it sits.
    CellRead(const CellRead&) = delete;
    CellRead& operator=(const CellRead&) = delete;

    /// Whether a cell is stored at the coordinate at all. A false reading
    /// still carries `Value::blank()`.
    bool exists() const noexcept { return exists_; }

    /// Whether the stored cell carries non-empty formula text.
    bool is_formula() const noexcept { return !formula_text_.empty(); }

    /// The cell's `formula_text`, verbatim (leading `=` not stripped).
    /// The view is backed by this object and stays valid for its lifetime.
    std::string_view formula_text() const noexcept { return formula_text_; }

    /// The cell's kept parse of `formula_text` (`Cell::tree`), or null. It
    /// is owned by the sheet and lives until the cell's formula is next
    /// written.
    const parser::AstNode* tree_root() const noexcept { return tree_root_; }

    /// The legacy array formula block the cell anchors (`Cell::array_block_rows`
    /// / `array_block_cols`); zero rows when it anchors none.
    std::uint32_t array_block_rows() const noexcept { return array_block_rows_; }
    std::uint32_t array_block_cols() const noexcept { return array_block_cols_; }

    /// Whether the formula is stored as a dynamic-array formula (`Cell::dynamic_array`).
    bool dynamic_array() const noexcept { return dynamic_array_; }

    /// The coordinate's effective value, as `resolve_cell_value` defines
    /// it. A Text payload is re-pointed at this object's own copy of the
    /// bytes, so it never aliases sheet storage.
    Value value() const noexcept { return is_text_ ? Value::text(text_payload_) : value_; }

   private:
    friend class Sheet;

    bool exists_ = false;
    bool is_text_ = false;
    bool dynamic_array_ = false;
    std::uint32_t array_block_rows_ = 0;
    std::uint32_t array_block_cols_ = 0;
    std::string formula_text_;
    const parser::AstNode* tree_root_ = nullptr;
    std::string text_payload_;
    Value value_ = Value::blank();
  };

  /// True when `(row, col)` addresses a cell inside the Excel grid.
  /// The single predicate every public coordinate entry point (C ABI
  /// setters, pivot/CF mutators) checks before handing an
  /// attacker-controlled `std::uint32_t` to the storage layer, whose own
  /// bounds checks are debug-only asserts.
  static constexpr bool coord_in_grid(std::uint32_t row, std::uint32_t col) noexcept {
    return row < kMaxRows && col < kMaxCols;
  }

  /// True when `[first_row..last_row] x [first_col..last_col]` is a
  /// well-ordered rectangle fully inside the Excel grid (both axes
  /// non-inverted and both corners in-grid).
  static constexpr bool rect_in_grid(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                                     std::uint32_t last_col) noexcept {
    return first_row <= last_row && first_col <= last_col && coord_in_grid(last_row, last_col);
  }

  /// Builds a sheet with the given display name. The name is adopted
  /// verbatim; callers are expected to supply a valid Excel sheet name
  /// (name validation will live in the workbook layer once it is wired up).
  ///
  /// Defined out-of-line because `spill_table_` (a `unique_ptr` to the
  /// forward-declared `SpillTable`) must see the complete deleter type at
  /// the point any constructor body is generated, including the implicit
  /// member-cleanup paths the compiler emits even under `-fno-exceptions`.
  explicit Sheet(std::string name);

  // Move-only. The explicit declarations are required because
  // `spill_table_` is a `unique_ptr<SpillTable>` to a forward-declared type;
  // the special members must be defined out-of-line where `SpillTable` is
  // complete. See sheet.cpp for the defaulted implementations.
  Sheet& operator=(const Sheet&) = delete;
  Sheet(Sheet&&) noexcept;
  Sheet& operator=(Sheet&&) noexcept;
  ~Sheet();

  /// An independent copy of this sheet named `name`, for a sheet copy inside
  /// the same workbook.
  ///
  /// Every member is rebuilt rather than aliased: a cell-owned Text result
  /// gets its own buffer, pivot tables are cloned without their cached
  /// result, and the mutex is fresh. Spill regions are not copied (the next
  /// recalc rebuilds them) and the enumeration revision starts at zero.
  ///
  /// Fields that would collide with the source in a saved package start
  /// fresh: `tab_selected`, `source_sheet_id`, the drawing target, the
  /// comment VML path, every hyperlink and printer-settings rId, and the
  /// `codeName` attribute of `<sheetPr>`. Note, validation `xr:uid`,
  /// threaded comment and mention GUIDs are re-derived with
  /// `derived_guid(old, name)`, so a reply's `parent_id` follows its thread.
  /// Formula text is copied verbatim; re-pointing references is the caller's.
  Sheet clone_as(std::string name) const;

  /// Current display name of the sheet.
  const std::string& name() const noexcept { return name_; }

  /// Replaces the display name.
  void set_name(std::string name) { name_ = std::move(name); }

  /// Whether this is an OOXML sheet type that Formulon intentionally treats
  /// as opaque (chartsheet, dialogsheet, macrosheet, or a future sheet
  /// type). Its XML part is carried through `Workbook::passthrough_parts()`
  /// while this lightweight Sheet preserves its place, name and visibility
  /// in the workbook's ordered `<sheets>` list.
  bool is_opaque_ooxml_sheet() const noexcept { return !opaque_ooxml_part_path_.empty(); }

  /// Marks this sheet as opaque OOXML metadata. `part_path` is the package
  /// path (for example `xl/chartsheets/sheet1.xml`) and `relationship_type`
  /// is the original workbook-relationship type URI.
  void set_opaque_ooxml_sheet(std::string part_path, std::string relationship_type) {
    opaque_ooxml_part_path_ = std::move(part_path);
    opaque_ooxml_relationship_type_ = std::move(relationship_type);
  }

  const std::string& opaque_ooxml_part_path() const noexcept { return opaque_ooxml_part_path_; }
  const std::string& opaque_ooxml_relationship_type() const noexcept { return opaque_ooxml_relationship_type_; }

  /// The sheet type: `kWorksheet` unless the sheet is opaque, then by the
  /// last segment of its relationship type.
  SheetKind kind() const noexcept;

  /// Stores a literal value at `(row, col)`.
  ///
  /// The cell's `formula_text` is reset to empty and `cached_value` is set
  /// to `v`. If the row's vector is shorter than `col + 1`, it is grown
  /// with default-constructed `Cell` instances (empty formula, blank
  /// cached value). If the row is not yet present in the map, it is
  /// created. `row` must satisfy `row < kMaxRows` and `col < kMaxCols`;
  /// out-of-range coordinates trip a debug assert. Callers (parser, OOXML
  /// reader) are responsible for validating coordinates before invoking
  /// the storage layer.
  ///
  /// If `(row, col)` is currently a phantom of a registered spill region,
  /// that region is eagerly cleared before the write proceeds: writing to a
  /// phantom semantically mutates the spill area, so the spill must be
  /// dropped. The spill anchor's own `cached_value` is left untouched and
  /// will be refreshed (or surface `#SPILL!`) on the next evaluation pass.
  void set_cell_value(std::uint32_t row, std::uint32_t col, Value v);

  /// Stores a text literal while copying its bytes into the cell's own
  /// heap-stable storage. This is for callers whose input buffer is only
  /// valid for the duration of the call (such as the C ABI); readers with a
  /// workbook-scoped shared-string store should use `set_cell_value`.
  /// Growth and spill-invalidation semantics match `set_cell_value`.
  void set_cell_text(std::uint32_t row, std::uint32_t col, std::string_view text);

  /// Stores a formula at `(row, col)`.
  ///
  /// The cell's `formula_text` is replaced with `formula` (move-stored as-is;
  /// no validation that it begins with `=` — the parser owns that contract)
  /// and `cached_value` is reset to `Value::blank()` until the evaluator
  /// populates a result. Growth and bounds semantics match `set_cell_value`.
  ///
  /// Eagerly clears any spill region covering `(row, col)` as a phantom; see
  /// `set_cell_value` for the rationale.
  ///
  /// `tree`, when given, must be the parse of `formula` and is kept for
  /// evaluation (see `FormulaTree`); without one the cell keeps none.
  void set_cell_formula(std::uint32_t row, std::uint32_t col, std::string formula,
                        std::unique_ptr<FormulaTree> tree = nullptr);

  /// Marks the formula at `(row, col)` as a dynamic-array formula (see
  /// `Cell::dynamic_array`). No-op for a cell that holds no formula.
  void set_cell_dynamic_array(std::uint32_t row, std::uint32_t col, bool dynamic);

  /// Makes the formula at `(row, col)` anchor a legacy array formula (CSE)
  /// block of `rows` x `cols` cells (see `Cell::array_block_rows`); a zero
  /// extent makes it an ordinary formula. No-op for a cell that holds no
  /// formula.
  void set_cell_array_block(std::uint32_t row, std::uint32_t col, std::uint32_t rows, std::uint32_t cols);

  /// Makes the formula at `(row, col)` a member of the shared-formula group
  /// covering it (see `Cell::shared_formula_member`); the next write of the
  /// cell's value or formula ends the membership. No-op for a cell that holds
  /// no formula.
  void set_cell_shared_formula_member(std::uint32_t row, std::uint32_t col);

  /// Sets or clears `Cell::uncalculated_since_entry` on the formula at `(row, col)`. No-op for a cell that holds no
  /// formula.
  void set_cell_uncalculated_since_entry(std::uint32_t row, std::uint32_t col, bool uncalculated);

  /// Replaces the text of the formula at `(row, col)` with an equivalent
  /// spelling or a reference-shift rewrite, keeping its cached value and
  /// marks until the next recalculation. No-op for a cell that holds no
  /// formula. `tree`, when given, must be the parse of `formula` and is kept
  /// as in `set_cell_formula`; without one the cell keeps none.
  void set_cell_formula_text(std::uint32_t row, std::uint32_t col, std::string formula,
                             std::unique_ptr<FormulaTree> tree = nullptr);

  /// Updates only the cached `Value` of an existing cell at `(row, col)`.
  ///
  /// The cell's `formula_text` is preserved exactly — this is the post-
  /// evaluation update path used by the recalc engine, which has just
  /// computed a fresh value for a formula cell and needs to write it back
  /// without erasing the formula. If the cell does not yet exist, it is
  /// created as a plain literal (empty `formula_text`, `cached_value = v`),
  /// growing the row vector exactly as `set_cell_value` would.
  ///
  /// Text-payload lifetime: when `v.is_text()`, the bytes are deep-copied
  /// into the cell's own `cached_text_owned` storage and the stored
  /// `cached_value` is rewritten to reference that internal buffer. This
  /// is what lets the recalc engine reset its per-evaluation `Arena`
  /// between cells without dangling any Text scalar previously committed
  /// here. The `set_cell_value` path retains the caller-owns lifetime
  /// contract (used by the OOXML reader where the SST owns the bytes and
  /// outlives the cell).
  ///
  /// Unlike `set_cell_value`, this method does NOT eagerly clear any
  /// spill region covering `(row, col)`: cached-value updates are not
  /// considered structural mutations of the cell, so phantoms continue to
  /// reflect their owning anchor's array. The recalc engine separately
  /// commits any new spill before reaching this method via
  /// `EvalContext::dispatch_array_result`.
  void set_cell_cached_value(std::uint32_t row, std::uint32_t col, Value v);

  /// `set_cell_cached_value` for a result the evaluator committed: the cell counts as calculated from here on, so
  /// its `Cell::uncalculated_since_entry` clears.
  void set_cell_calculated_value(std::uint32_t row, std::uint32_t col, Value v);

  /// Updates a cached value without copying Text bytes. The caller must
  /// provide Text storage that outlives this Sheet and must not pass a view
  /// backed by this cell's previous `cached_text_owned` allocation.
  ///
  /// OOXML/XLSB readers use this for workbook-owned shared-string storage;
  /// evaluator results must use `set_cell_cached_value` instead.
  void set_cell_cached_value_borrowed(std::uint32_t row, std::uint32_t col, Value v);

  /// The setter `load_literal_cell` stands in for: `set_cell_cached_value_borrowed` (XLSB) or `set_cell_value`
  /// (OOXML), each on a coordinate that holds no cell.
  enum class LoadedLiteral : std::uint8_t { kCachedValue, kValue };

  /// A reader's row reserve across `load_literal_cell` calls: a row with no stored column reserves as many columns
  /// as the reader stored in the row it wrote before. Unused capacity stays at or below cells already charged.
  struct LoadRowReserve {
    std::uint32_t row = kMaxRows;
    std::size_t in_row = 0;
    std::size_t previous = 0;
  };

  /// Reader-only: stores the non-blank literal `v` at `(row, col)`, explicitly formatted with `*xf` when engaged,
  /// under one lock and one row lookup, with the outcome of `as` followed by `set_cell_xf_index`. Returns false and
  /// changes nothing when the coordinate already holds a cell; `*row_created` reports whether the write added the
  /// row node.
  bool load_literal_cell(std::uint32_t row, std::uint32_t col, Value v, std::optional<std::uint32_t> xf,
                         LoadedLiteral as, LoadRowReserve& reserve, bool* row_created);

  /// Stores a whole-string phonetic-kana annotation on the cell at
  /// `(row, col)`.
  ///
  /// This is the authoring entry point (C ABI / bindings): the caller
  /// supplies a reading with no span vocabulary, so the annotation is
  /// recorded as a single run covering the cell's surface text end to
  /// end. Readers that do have spans call `set_cell_phonetic_runs`
  /// instead.
  ///
  /// If the cell does not yet exist at `(row, col)` it is created as a
  /// default-constructed slot (empty `formula_text`, blank
  /// `cached_value`); growth and bounds semantics match
  /// `set_cell_value`. Passing an empty `phonetic` clears any previous
  /// annotation. This method does NOT touch the cell's stored value or
  /// formula, and does NOT eagerly clear any covering spill region.
  void set_cell_phonetic(std::uint32_t row, std::uint32_t col, std::string_view phonetic);

  /// Replaces the cell's phonetic annotation with `runs`, each covering
  /// the surface-text span it names.
  ///
  /// Used by the OOXML readers after a Text cell is committed to carry
  /// the `<rPh>` blocks from the cell's source `<si>` (SST) or `<is>`
  /// (inline string) onto the cell. PHONETIC reads them directly via the
  /// lazy dispatch path and the writer emits one `<rPh>` per run on save.
  /// Cell creation, bounds and spill semantics match
  /// `set_cell_phonetic`; passing an empty vector clears the annotation.
  void set_cell_phonetic_runs(std::uint32_t row, std::uint32_t col, std::vector<PhoneticRun> runs);

  /// Replaces the formatted runs of the text the cell holds; their texts joined are that text. An empty list
  /// removes them, and so does every later value or formula write. A coordinate that stores no text has no runs, so
  /// the call changes nothing there.
  void set_cell_format_runs(std::uint32_t row, std::uint32_t col, std::vector<TextRun> runs);

  /// Whether any cell was ever given formatted runs, so a walk that only looks for them can skip the sheet.
  bool may_have_format_runs() const noexcept { return may_have_format_runs_; }

  /// The formatted runs of every cell that has some, in row-major order.
  std::vector<const std::vector<TextRun>*> cell_format_runs() const;

  /// Calls `edit` with every formatted run that states a font, to change that font in place.
  void edit_cell_run_fonts(const std::function<void(FontRecord&)>& edit);

  /// Stores the `<phoneticPr>` block that belongs with those runs.
  ///
  /// Independent of `set_cell_phonetic_runs` so a caller that edits only
  /// the readings does not silently reset the guide's font, kana form and
  /// alignment. The writer emits the element only for a cell that has
  /// runs, so setting these on an unannotated cell has no on-disk effect.
  ///
  /// `explicit_pr` records whether the triple came from an explicit
  /// `<phoneticPr>` (the default, and what every setter means) rather than
  /// the all-zero state an absent element resolves to; it only feeds
  /// `Cell::phonetic_present`.
  void set_cell_phonetic_props(std::uint32_t row, std::uint32_t col, PhoneticProperties props, bool explicit_pr = true);

  /// Sets the cell's "Show Phonetic" display flag (`<c ph="1">`),
  /// materialising a blank cell when needed. Value writes leave it alone.
  void set_cell_show_phonetic(std::uint32_t row, std::uint32_t col, bool show);

  /// Gives `(row, col)` its own format `xf_index`. A cell with content keeps
  /// it as an explicit assignment; a blank coordinate becomes a style run,
  /// never a stored cell. A blank xf 0 is kept only where the row (else
  /// column) format is non-zero, so it overrides something; elsewhere the
  /// coordinate is left with no format of its own.
  void set_cell_xf_index(std::uint32_t row, std::uint32_t col, std::uint32_t xf_index);

  /// Drops the coordinate's own format: a cell with content goes to xf 0 with
  /// no explicit assignment, a blank coordinate stops existing. Either then
  /// inherits row / column style again.
  void clear_cell_xf_index(std::uint32_t row, std::uint32_t col);

  /// Sets the coordinate's xf and explicit-assignment mark exactly, as
  /// captured for undo, under the rules of `set_cell_xf_index`; xf 0 without
  /// the mark is `clear_cell_xf_index`.
  void restore_cell_style(std::uint32_t row, std::uint32_t col, std::uint32_t xf_index, bool explicit_xf);

  /// The coordinate's own format: a stored cell's `{xf_index,
  /// has_explicit_xf}` (a stored cell owns its style), a style run's `{xf,
  /// true}`, else nullopt. The only per-coordinate own-format read.
  std::optional<StyleSlot> cell_style_at(std::uint32_t row, std::uint32_t col) const;

  /// Whether `(row, col)` holds a stored cell or a style run.
  bool has_cell_or_style(std::uint32_t row, std::uint32_t col) const;

  /// Gives the blank columns of `[first, end)` in `row` the format `xf` as
  /// style runs, replacing the runs there; stored cells are left alone. A
  /// resulting xf 0 survives only where the axis format is non-zero. Returns
  /// the runs the row gained.
  std::size_t set_style_runs(std::uint32_t row, std::uint32_t first, std::uint64_t end, std::uint32_t xf);

  /// Drops the style runs of `[first, end)` in `row`.
  void clear_style_runs(std::uint32_t row, std::uint32_t first, std::uint64_t end);

  /// Gives every style-run column of `[first, end)` in `row` the format
  /// `map(xf)`, each exactly once; absent and stored columns are untouched.
  /// Returns the runs the row gained.
  std::size_t remap_style_runs(std::uint32_t row, std::uint32_t first, std::uint64_t end, const XfMap& map);

  /// Writes one planned piece of a range restyle: stored cells that do not
  /// own their style take `xf`, style-run columns are owners and are skipped,
  /// absent columns get runs of `xf`. Returns the runs the row gained.
  std::size_t apply_planned_run(std::uint32_t row, std::uint32_t first, std::uint64_t end, std::uint32_t xf);

  /// Drops every xf-0 style-run column whose axis format is xf 0, so an
  /// explicit default exists only where it overrides a row or column format,
  /// and erases the rows left with neither cells nor runs. Loaders call it
  /// once the sheet's layout is applied.
  void apply_blank_slot_rule();

  /// Loader entry for one blank formatted coordinate: gives `(row, col)` a
  /// style run of `xf` (xf 0 included) unless a stored cell is there, without
  /// the explicit-default rule, which `apply_blank_slot_rule` applies once the
  /// layout is complete. Returns the runs the row gained.
  std::size_t load_style_run(std::uint32_t row, std::uint32_t col, std::uint32_t xf);

  /// Returns a non-owning pointer to the cell at `(row, col)`, or `nullptr`
  /// when the coordinate is not in storage.
  ///
  /// A stored cell has content (a formula, a non-blank value, phonetic state
  /// or an array role); a blank coordinate with its own format is a style
  /// run and returns `nullptr` here (see `cell_style_at`). Clearing a cell's
  /// content removes it, leaving a run when it owned a format. A stored cell
  /// may still hold a blank value beside a formula or phonetic state.
  ///
  /// `cell_at` is intentionally narrow: it does not consult the spill
  /// table. Phantom cells of a spill region therefore return `nullptr` here
  /// (or whatever literal was stored before the spill was committed).
  /// Callers that need the spill-aware effective value should use
  /// `resolve_cell_value` instead.
  ///
  /// The returned pointer is invalidated by `RowCells::ensure` of a column the
  /// row does not hold yet (a middle insert moves later cells, an append may
  /// reallocate), by `RowCells::shift_cols_from` and `RowCells::erase_cols`
  /// (`insert_cols` / `delete_cols`), and by anything that drops the row
  /// itself (`delete_rows`, or an insert that pushes it past `kMaxRows`). A
  /// stale pointer after a middle insert points at a different live cell, so
  /// sanitizers cannot catch it. Every `set_cell_*` entry point can reach
  /// `ensure`, so in practice a caller must not retain the pointer across any
  /// mutation of that row.
  ///
  /// A rehash of `rows_` is not one of the hazards: `std::unordered_map`
  /// keeps pointers and references to its elements valid across a rehash, so
  /// neither the `RowCells` object nor the heap buffer its cells live in
  /// moves. Naming the rehash would send a caller to guard the one operation
  /// that is safe while leaving `ensure` — the one that is not — unguarded.
  const Cell* cell_at(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Drops the stored cell or style-run column at `(row, col)`, if any, so the
  /// coordinate reads as never written. Does not touch the dependency graph or spill state; use
  /// `Workbook` setters for a user-visible edit.
  void erase_cell(std::uint32_t row, std::uint32_t col);

  /// Convenience predicate equivalent to `cell_at(row, col) != nullptr`.
  bool has_cell(std::uint32_t row, std::uint32_t col) const noexcept;

  /// True when any cell of the sheet holds formula text.
  bool has_formula_cells() const;
  /// How many cells of the sheet hold formula text.
  std::size_t formula_cell_count() const;

  /// Parses a formula cell into `arena`; nullptr when it does not parse. Every caller passes the same parser.
  using FormulaCellParser = const parser::AstNode* (*)(const Cell& cell, Arena& arena);
  /// Lists into `out` the name spellings a parsed formula mentions. Every caller passes the same lister.
  using NameMentionLister = void (*)(const parser::AstNode& root, std::vector<std::string_view>& out);
  /// The formula cells, in (row, col) order and distinct, whose parse `list` reports mentioning a spelling that
  /// `sheet_names::write_collides` with one of `names`, and with `with_unparsed` every one `parse` cannot read.
  /// May hold more: a cell rewritten or cleared since it was indexed keeps its old postings, so a caller re-tests
  /// each. The first lookup builds the index; a structural edit or a copy drops it. Only write paths under the
  /// workbook's compound lock look it up, never a recalc.
  std::vector<std::pair<std::uint32_t, std::uint32_t>> formula_cells_mentioning(const std::vector<std::string>& names,
                                                                                bool with_unparsed,
                                                                                FormulaCellParser parse,
                                                                                NameMentionLister list);

  /// Number of stored cells and style-run columns, plus spill phantoms on
  /// neither.
  ///
  /// A coordinate counts while it has content or its own format (a non-zero
  /// one, or an explicit default kept where it overrides a row or column
  /// format). Clearing the content of an unformatted cell removes it from the
  /// count. Matches `cell_enumeration_rows`.
  std::size_t cell_count() const noexcept;

  /// One row of the flat cell enumeration: `row` and the running count of
  /// enumerated coordinates up to and including it.
  struct EnumerationRow {
    std::uint32_t row = 0;
    std::uint64_t end = 0;
  };

  /// The rows holding a stored cell, a style run or a spill phantom,
  /// ascending, each with the running coordinate count; the last `end` is
  /// `cell_count()`. Memory follows the rows, not the coordinates.
  std::vector<EnumerationRow> cell_enumeration_rows() const;

  /// The column of the `ordinal`-th enumerated coordinate of `row`, in
  /// ascending column order over stored cells, style runs and spill phantoms,
  /// or nullopt past the row's last one.
  std::optional<std::uint32_t> cell_enumeration_col(std::uint32_t row, std::uint64_t ordinal) const;

  /// Returns the inclusive bounding box of every populated coordinate that
  /// intersects `[first_row..last_row] x [first_col..last_col]`, or
  /// `std::nullopt` when the query is invalid, empty, or contains no content.
  ///
  /// A stored coordinate is populated when its cell has formula text or a
  /// non-blank cached value. A committed dynamic-array spill contributes its
  /// whole rectangle (clipped to the query), without enumerating phantom
  /// cells. Blocked spill footprints are intentionally not included. The
  /// complete read takes `spill_mutex_` once, so the returned copy is an
  /// atomic snapshot relative to cell and spill mutations; no row, cell, or
  /// spill-table references escape the lock.
  std::optional<PopulatedExtent> populated_extent(std::uint32_t first_row, std::uint32_t first_col,
                                                  std::uint32_t last_row, std::uint32_t last_col) const noexcept;

  /// The last row used since the sheet was created or loaded, which is where
  /// Excel ends a whole-column database: a row stays used when what used it
  /// goes. A row is used by a cell with content or its own format, a row
  /// format, a custom height, a hidden flag, a merge that is not of whole
  /// columns, a note, a thread, or its record in a loaded file. An outlined row
  /// uses the row after it too. `std::nullopt` when no row was. A spill's
  /// phantom cells are not counted.
  std::optional<std::uint32_t> last_used_row() const noexcept;

  /// Counts `row` as used from here on. Loaders call it for every row record.
  void raise_used_row(std::uint32_t row);

  /// Counts the rows the layout, merges, notes and threads use now as used from
  /// here on. Call before an edit through a mutable accessor that can take a
  /// row format, height, hidden flag, outline level, note or thread away.
  /// Setting a row format or remapping formats needs no call: every row either
  /// one touches stays formatted.
  void keep_used_rows();

  /// Returns the coordinates of every cell with formula text inside
  /// `[first_row..last_row] x [first_col..last_col]`, in column-major order.
  ///
  /// Answered from a per-sheet formula-cell index rather than a row walk, so
  /// the cost is proportional to the formula cells found (plus one probe per
  /// column holding a formula), never to the rectangle's area or to the
  /// sheet's literal content. Takes `spill_mutex_` for the whole read.
  std::vector<CellAddress> formula_cells_in(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                                            std::uint32_t last_col) const;

  /// A formula cell's coordinate and the cell stored there.
  struct FormulaCellRef {
    CellAddress at;
    const Cell* cell;
  };

  /// `formula_cells_in` with each cell looked up in the same read under `spill_mutex_`. The pointers stay valid
  /// until the sheet's cells are next mutated.
  std::vector<FormulaCellRef> formula_cell_refs_in(std::uint32_t first_row, std::uint32_t first_col,
                                                   std::uint32_t last_row, std::uint32_t last_col) const;

  /// Every formula cell of the sheet, in the order `formula_cells_in` returns.
  std::vector<CellAddress> all_formula_cells() const { return formula_cells_in(0U, 0U, kMaxRows - 1U, kMaxCols - 1U); }

  /// The legacy array formula (CSE) blocks anchored inside `[0..last_row] x [0..last_col]`, each as the rectangle
  /// its anchor's extent covers, anchors in the order `formula_cells_in` returns them. One read under
  /// `spill_mutex_`.
  std::vector<MergeRange> array_blocks_in(std::uint32_t last_row, std::uint32_t last_col) const;

  /// Every legacy array formula block of the sheet, as `array_blocks_in` returns them.
  std::vector<MergeRange> array_blocks() const { return array_blocks_in(kMaxRows - 1U, kMaxCols - 1U); }

  /// One populated coordinate handed to a `cells_in_range` visitor.
  struct RangeCell {
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    /// Stored formula text verbatim (leading `=` kept); empty for a literal
    /// or a spill phantom.
    std::string_view formula_text;
    /// The effective value; a Text payload aliases sheet storage.
    Value value = Value::blank();
  };

  /// `cells_in_range` result once the rectangle holds no further cell.
  static constexpr std::uint64_t kCellCursorEnd = std::numeric_limits<std::uint64_t>::max();

  /// Visits, in row-major order, at most `limit` populated coordinates of
  /// `[first_row..last_row] x [first_col..last_col]` starting at `cursor`
  /// (`row * kMaxCols + col`), and returns the cursor of the next populated
  /// coordinate, or `kCellCursorEnd`.
  ///
  /// Populated means a stored cell with formula text or a non-blank value,
  /// or a committed spill phantom. Cost is proportional to the rectangle's
  /// rows from the cursor on plus the cells visited, never to its area.
  /// `limit` must be positive. `visit` runs under the sheet lock, so it must
  /// copy what it keeps and must not call back into this sheet.
  std::uint64_t cells_in_range(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                               std::uint32_t last_col, std::uint64_t cursor, std::uint32_t limit,
                               void (*visit)(const RangeCell& cell, void* ctx), void* ctx) const;

  /// Monotonically changes whenever the flat stored-cell / spill-phantom
  /// address set changes. C-ABI iteration uses it to invalidate its
  /// per-handle sorted-address cache after any sheet mutation.
  ///
  /// Read without taking `spill_mutex_`, which is why the counter is atomic:
  /// a cache-validity check must not be a data race against the mutators
  /// that bump it. Relaxed ordering is enough — the value orders nothing,
  /// it only has to differ once a mutation has happened.
  std::uint64_t cell_enumeration_revision() const noexcept { return cell_enumeration_revision_.get(); }

  /// Read-only access to the underlying row map.
  ///
  /// Exposed so consumers (e.g. the OOXML writer) can iterate populated
  /// rows in their own order without paying for an intermediate copy. A
  /// mutating `Sheet` operation invalidates iterators into the map, and a
  /// `Cell` reached through it carries exactly the lifetime `cell_at`
  /// documents.
  ///
  /// This is the one deliberate escape hatch from `spill_mutex_`: it hands
  /// out the guarded map itself, so the caller — not the sheet — is
  /// responsible for there being no concurrent mutation for as long as the
  /// reference is used. Callers that cannot guarantee that must read through
  /// `read_range` / `read_formula_cell` / `resolve_cell_value`, which take
  /// the lock and return copies.
  const std::unordered_map<std::uint32_t, RowCells>& rows() const noexcept { return rows_; }

  // ---------------------------------------------------------------------------
  // Dynamic-array spill API
  // ---------------------------------------------------------------------------

  /// Returns whether a spill footprint would collide with this sheet's
  /// current contents. The predicate is conservative: zero-sized,
  /// out-of-grid, or overflowing footprints collide. Only the stored Cell at
  /// the requested anchor and any spill region currently anchored there are
  /// ignored so callers can re-evaluate an existing producer without
  /// self-collision. Other stored cells, spill rectangles (including their
  /// anchors and phantoms), and *any* merged range intersecting the footprint
  /// collide; a merge at the requested anchor is not exempt. The sheet lock
  /// is held for the complete read.
  ///
  /// This is the boolean face of `probe_spill_footprint` and is computed by
  /// it: `would_collide == (probe != kAdmissible)`. The two verdicts cannot
  /// disagree because there is only one body.
  bool spill_would_collide(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                           std::uint32_t cols) const noexcept;

  /// Why a spill footprint would be refused, or that it would be accepted.
  /// Both refusals surface as `#SPILL!` in a cell; they are reported apart
  /// so a caller can tell "the rectangle leaves the grid" from "something
  /// occupies it" without re-deriving either.
  enum class SpillAdmission : std::uint8_t {
    kAdmissible,
    kOutsideGrid,
    kBlocked,
  };

  /// A probe's verdict plus, when it is not admissible, why: `kOutsideGrid`
  /// is always `kBeyondEdge`, and `kBlocked` takes the first obstruction in
  /// row-major order.
  struct SpillProbe {
    SpillAdmission admission = SpillAdmission::kAdmissible;
    SpillCause cause = SpillCause::kOccupied;
  };

  /// Decides whether a `rows` x `cols` footprint anchored at `(anchor_row,
  /// anchor_col)` could commit, **without building or committing any
  /// values**.
  ///
  /// This is the admission half of `commit_spill` on its own, so a producer
  /// whose result would be refused can learn that before materialising it.
  /// That matters for a footprint the size of a grid axis: a whole-column
  /// rectangle is 1,048,576 cells, and a caller that had to materialise one
  /// to discover it is blocked would pay ~25 MB and a million writes for an
  /// answer that is `#SPILL!`.
  ///
  /// The scan is proportional to what the sheet actually stores inside the
  /// rectangle, not to the rectangle's area: it walks the stored rows or
  /// probes the rectangle's rows, whichever set is smaller, and within a row
  /// only the stored cells inside the column span. A blocker
  /// far outside the populated data — the case that shows the footprint is
  /// the full declared rectangle rather than the used range — is found at
  /// the cost of the cells that exist, not the cells the rectangle spans.
  ///
  /// `scan_steps` (when non-null) receives the work the admission scan did:
  /// one step per row visited or probed, plus one per cell inspected. It
  /// exists so that proportionality is testable — an area-proportional
  /// implementation returns the same verdict, only slower, so nothing but a
  /// count distinguishes them. Counting inspected cells alone would not: a
  /// scan that probes a million empty rows inspects almost nothing while
  /// doing a million lookups, so the row visits have to be counted too.
  ///
  /// Only a `kBlocked` verdict pays for the cause, a second row-major scan
  /// bounded by the same stored cells; the admissible path is unchanged.
  ///
  /// Pure: no cached state is built or updated, and the sheet is unchanged.
  /// The only shared state touched is `spill_mutex_`, held for the read.
  SpillProbe probe_spill_footprint(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                   std::uint32_t cols, std::uint64_t* scan_steps = nullptr) const noexcept;

  /// Records a refused footprint: writes `#SPILL!` to the anchor cell and
  /// remembers the rectangle so the anchor is retried once whatever occupies
  /// it goes away.
  ///
  /// Callers that refuse a spill on their own — because `probe_spill_footprint`
  /// told them to, and they skipped materialising the values — must route the
  /// refusal through here rather than returning `#SPILL!` directly. Skipping
  /// the registration leaves the anchor with no remembered rectangle, and the
  /// blocked-spill release machinery then has nothing to retry when the
  /// blocker is cleared. `commit_spill` refuses through this same body, so
  /// the two paths cannot drift. `cause` is the probe's.
  void reject_spill_footprint(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                              std::uint32_t cols, SpillCause cause);

  /// Returns the spill region anchored at `(row, col)`, or `nullptr` when
  /// no region is anchored there. The returned pointer is valid until the
  /// next mutating call to the spill API (`commit_spill`, `clear_spill`)
  /// or to a cell-mutating call that triggers eager invalidation.
  ///
  /// That lifetime governs the region's `Value`s as well, not just the
  /// pointer: a Text cell in `cells` views bytes inside the region's own
  /// `owned_strings`, so a copy of such a `Value` dangles the moment the
  /// region is cleared even though the copy itself looks self-contained.
  /// A caller whose values outlive the region — anything that stages them
  /// for later evaluation — must use `read_spill_region_at_anchor`, which
  /// re-homes the bytes while the lock is held.
  const SpillRegion* spill_region_at_anchor(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Returns the spill region whose phantom area covers `(row, col)`, or
  /// `nullptr` when no region covers it. Returns `nullptr` for the
  /// region's anchor cell itself: only phantom coordinates match. Lookup
  /// scans the registered spill rectangles, avoiding a per-phantom index.
  /// Use `spill_region_at_anchor` to look up by anchor.
  ///
  /// The scan runs once per coordinate — every scalar read and every write
  /// that checks for spill invalidation pays it — so it consults a row-band
  /// index and visits only the regions sharing the coordinate's band, plus
  /// any region tall enough to be kept outside the index.
  ///
  /// Carries the same borrowed-Text lifetime as `spill_region_at_anchor`.
  const SpillRegion* spill_region_covering(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Appends the row-major cells of the region anchored at `(row, col)` to
  /// `out_cells` and reports the region's shape through `out_rows` /
  /// `out_cols` (either may be null). Returns false, appending nothing, when
  /// no region is anchored there.
  ///
  /// This is the read for callers whose values outlive the region. Every
  /// Text payload is copied into `text_arena` inside the same critical
  /// section that read it, so the appended values depend on the arena's
  /// lifetime instead of the sheet's — the same trade `read_formula_cell`
  /// makes for a single cell.
  bool read_spill_region_at_anchor(std::uint32_t row, std::uint32_t col, Arena& text_arena,
                                   std::vector<Value>& out_cells, std::uint32_t* out_rows,
                                   std::uint32_t* out_cols) const;

  /// Returns the coordinates of every phantom cell across all registered
  /// spill regions on this sheet. Each region's anchor is excluded because
  /// it already occupies a real slot in the cell store; only the phantoms
  /// (which live solely in the spill table and are absent from `rows()`)
  /// are returned. The result is unordered — callers that need a
  /// deterministic order must sort it — and empty when the sheet hosts no
  /// spill regions.
  ///
  /// Exposed so flat-enumeration consumers (cell iteration, used-range
  /// computation) can surface spill phantoms alongside the stored cells;
  /// a phantom's effective value is read back through `resolve_cell_value`.
  ///
  /// The vector is proportional to the phantom count, which is a spill
  /// rectangle's whole area: `=SEQUENCE(1048576)` materialises eight
  /// megabytes here. A consumer that only feeds the addresses into another
  /// container should call `for_each_spill_phantom` and skip the
  /// intermediate copy.
  std::vector<CellAddress> spill_phantom_addresses() const;

  /// Invokes `visit(address, ctx)` once per phantom coordinate, in
  /// unspecified order, while the sheet lock is held. Same coordinate set as
  /// `spill_phantom_addresses` without materialising it.
  ///
  /// `visit` must not call back into this sheet: the lock is non-recursive.
  /// A plain function pointer plus context rather than `std::function`,
  /// which would cost binary size for one call site.
  void for_each_spill_phantom(void (*visit)(CellAddress address, void* ctx), void* ctx) const;

  /// Returns every anchor whose last attempted spill footprint intersects the
  /// supplied rectangle.  The returned coordinates are copies, so callers
  /// may release the sheet lock before marking the anchors dirty in the
  /// workbook dependency graph.  This is a read-only query: unlike
  /// `commit_spill`, it never records a new blocked footprint.
  std::vector<CellAddress> blocked_spill_anchors_intersecting(std::uint32_t first_row, std::uint32_t first_col,
                                                              std::uint32_t rows, std::uint32_t cols) const;

  /// Returns every currently committed spill anchor whose materialised
  /// rectangle intersects the supplied rectangle. Coordinates are copies so
  /// callers may release the sheet lock before marking the anchors dirty.
  std::vector<CellAddress> committed_spill_anchors_intersecting(std::uint32_t first_row, std::uint32_t first_col,
                                                                std::uint32_t rows, std::uint32_t cols) const;

  /// Replaces the rectangles of the worksheet tables on this sheet. A spill of
  /// more than one cell that touches one is refused, as Excel refuses a spill
  /// range in a table. Returns the rectangles it replaced.
  std::vector<MergeRange> set_table_spill_barriers(std::vector<MergeRange> rects);

  /// Returns all currently blocked spill anchors.  Structural workbook edits
  /// use this after remapping the sheet-local table to mark surviving formula
  /// anchors dirty.  The returned coordinates are copies.
  std::vector<CellAddress> blocked_spill_anchors() const;

  /// Returns copies of the full blocked-footprint records.  Workbook
  /// structural edits snapshot these before formula text rewrites (which may
  /// temporarily clear an anchor entry), then restore the records at their
  /// mapped coordinates after the cell move.
  std::vector<BlockedSpillFootprint> blocked_spill_footprints() const;

  /// Returns a copy of the blocked-footprint record anchored at `(row, col)`,
  /// or `nullopt` when that cell is not a blocked spill anchor. One hash
  /// lookup under the spill mutex.
  std::optional<BlockedSpillFootprint> blocked_spill_footprint_at(std::uint32_t row, std::uint32_t col) const;

  /// Returns a copy of the committed spill rectangle covering `(row, col)`.
  /// The anchor itself is included, unlike `spill_region_covering`, because
  /// mutation callers need the complete rectangle before they clear it.
  std::optional<SpillFootprint> committed_spill_footprint_covering(std::uint32_t row, std::uint32_t col) const;

  /// Returns the legacy array formula (CSE) block containing `(row, col)`,
  /// anchor included, as its anchor and extent (`Cell::array_block_rows`),
  /// or `nullopt` when no block contains it.
  std::optional<SpillFootprint> array_block_covering(std::uint32_t row, std::uint32_t col) const;

  /// Returns copies of every currently committed spill rectangle. The sheet
  /// spill mutex is held exactly once for the snapshot and no references to
  /// the spill table escape. Blocked footprints are intentionally excluded.
  std::vector<SpillFootprint> committed_spill_footprints() const;

  /// Returns copies of the committed spill rectangles sharing a cell with the
  /// inclusive rectangle, in no particular order. Costs the spills near its
  /// rows, not every spill of the sheet.
  std::vector<SpillFootprint> committed_spill_footprints_in(std::uint32_t first_row, std::uint32_t first_col,
                                                            std::uint32_t last_row, std::uint32_t last_col) const;

  /// Restores blocked-footprint records at their already-mapped coordinates.
  /// Degenerate records and anchors off the grid are ignored; a rectangle
  /// running past the edge is kept, as the refusal recorded it. Intended for
  /// the workbook's lock-aware structural-edit path.
  void restore_blocked_spill_footprints(std::vector<BlockedSpillFootprint> footprints);

  // ---------------------------------------------------------------------------
  // Error-detail side record
  // ---------------------------------------------------------------------------
  //
  // The rich detail of an error cell, keyed by address. A blocked spill
  // anchor is never in it (its footprint is the detail), nor is a pivot
  // anchor (its `BlockedReport` is). A spilled element's detail lives in its
  // region instead (`spill_element_detail_at`); the rectangle readers see
  // both. The accessors take `spill_mutex_`; the readers and
  // `clear_error_detail` return after one relaxed load of the counts when
  // both records are empty.

  /// The detail recorded for stored cell `(row, col)`, or nullopt.
  std::optional<CellErrorDetail> error_detail_at(std::uint32_t row, std::uint32_t col) const;

  /// The detail of the spilled error element at `(row, col)`, or nullopt.
  std::optional<CellErrorDetail> spill_element_detail_at(std::uint32_t row, std::uint32_t col) const;

  /// How many spilled elements carry a detail.
  std::size_t spill_element_detail_count() const noexcept { return spill_element_detail_count_.get(); }

  /// True when a cell or spilled element of the inclusive rectangle has a detail.
  bool has_error_detail_in(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                           std::uint32_t last_col) const;

  /// Appends to `out` the details of the cells and spilled elements of the
  /// inclusive rectangle, in no particular order.
  void error_details_in(std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                        std::uint32_t last_col, std::vector<std::pair<CellAddress, CellErrorDetail>>* out) const;

  /// Records `detail` for `(row, col)`, replacing any earlier one.
  void set_error_detail(std::uint32_t row, std::uint32_t col, CellErrorDetail detail);

  /// Drops the detail of `(row, col)`, if any.
  void clear_error_detail(std::uint32_t row, std::uint32_t col);

  /// True when any cell or spilled element of the sheet has a detail.
  bool has_error_details() const noexcept {
    return error_detail_count_.get() != 0U || spill_element_detail_count_.get() != 0U;
  }

  /// Copies of every spilled element's detail with its address, in no particular order.
  std::vector<std::pair<CellAddress, CellErrorDetail>> spill_element_details() const;

  /// Copies of every stored cell's detail with its address, in (row, col) order.
  std::vector<std::pair<CellAddress, CellErrorDetail>> error_details() const;

  /// Replaces the whole record with `entries`; the structural-edit path uses
  /// it to put the details back at their mapped addresses.
  void replace_error_details(std::vector<std::pair<CellAddress, CellErrorDetail>> entries);

  // ---------------------------------------------------------------------------
  // Opaque rich-value side record
  // ---------------------------------------------------------------------------
  //
  // The unmodelled rich value a loaded cell carries, keyed by address. It
  // moves with row/column edits (`shift_sheet_metadata`) and is dropped by
  // any write of the cell's value or formula, by `erase_cell`, and by a
  // cached value other than #VALUE!. Locking as for the error details.

  /// The value recorded for `(row, col)`, or nullopt.
  std::optional<OpaqueRichValue> rich_value_at(std::uint32_t row, std::uint32_t col) const;

  /// Records `value` for `(row, col)`, replacing any earlier one.
  void set_rich_value(std::uint32_t row, std::uint32_t col, OpaqueRichValue value);

  /// Drops the value of `(row, col)`, if any.
  void clear_rich_value(std::uint32_t row, std::uint32_t col);

  /// True when any cell of the sheet carries a value.
  bool has_rich_values() const noexcept { return rich_value_count_.get() != 0U; }

  /// Copies of every recorded value, in (row, col) order.
  std::vector<CellRichValue> rich_values() const;

  /// Returns the spill-aware effective value of `(row, col)`:
  ///
  ///   1. If the cell is a phantom of a spill region, returns the
  ///      corresponding row-major cell value from that region.
  ///   2. Else if a literal/formula `Cell` is stored at `(row, col)`,
  ///      returns its `cached_value`.
  ///   3. Else returns `Value::blank()`.
  ///
  /// The anchor cell of a spill region falls into case 2 (its
  /// `cached_value` was set by `commit_spill` to the region's first
  /// row-major cell), so anchors round-trip correctly without a special
  /// case in the caller.
  Value resolve_cell_value(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Appends the effective value of every coordinate in the rectangle
  /// `[first_row, last_row] x [first_col, last_col]` to `out`, in row-major
  /// order, taking the sheet lock once for the whole rectangle.
  ///
  /// Reading a rectangle a cell at a time costs two lock acquisitions per
  /// cell — one for `cell_at`, one for `resolve_cell_value` — which dominates
  /// a wide aggregate such as `SUM(A1:A100000)`. Each appended value is what
  /// `resolve_cell_value` would return, except that a coordinate holding a
  /// formula is appended as its *cached* value and its position in `out` is
  /// collected in `formula_indices`. Evaluating a formula re-enters the sheet
  /// and would deadlock on the non-recursive lock, so the caller re-resolves
  /// those positions itself after this returns.
  ///
  /// Text payloads are copied into `text_arena` under the same lock, so the
  /// appended values keep the arena's lifetime rather than the sheet's. A
  /// cell's Text bytes live in the cell's own allocation (freed by the next
  /// `set_cell_cached_value`) or in a spill region's `owned_strings` (freed
  /// when the region is cleared); pushing those views into `out` would leave
  /// the caller holding them across exactly the mutations a rectangle-wide
  /// read is meant to be insulated from.
  ///
  /// A reversed or out-of-range rectangle appends nothing.
  void read_range(std::uint32_t first_row, std::uint32_t last_row, std::uint32_t first_col, std::uint32_t last_col,
                  Arena& text_arena, std::vector<Value>& out, std::vector<std::size_t>& formula_indices) const;

  /// Copies `(row, col)`'s formula text and effective value into `out`
  /// under a single acquisition of the sheet lock.
  ///
  /// This is the read every evaluator path must use when it needs a cell's
  /// formula: `cell_at` hands back a raw `Cell*` and releases the lock, so
  /// its caller then reads `formula_text` and `cached_value` while another
  /// thread may be inside `set_cell_cached_value` rewriting exactly those
  /// fields — and, for a Text result, freeing the buffer the previous
  /// `cached_value` pointed at. Taking both fields inside the one critical
  /// section and handing back owned copies removes the window entirely; the
  /// reader's copies stay valid however the cell is subsequently rewritten.
  ///
  /// The value follows `resolve_cell_value`, so a spill phantom reads as
  /// its region's cell and an out-of-grid coordinate reads as blank. A
  /// coordinate with no stored cell yields `out.exists() == false`.
  void read_formula_cell(std::uint32_t row, std::uint32_t col, CellRead& out) const;

  /// Registers a spill region anchored at `(anchor_row, anchor_col)` with
  /// the given dimensions and row-major cell payload.
  ///
  /// Behaviour:
  ///
  ///   * Any existing region anchored at `(anchor_row, anchor_col)` is
  ///     cleared first (including its reverse-map entries).
  ///   * The would-be footprint is checked through `spill_would_collide`.
  ///     Only the stored Cell at the anchor is ignored. Any other occupied
  ///     stored cell, intersection with another spill rectangle, or
  ///     intersection with a merged range (including a merge at the anchor)
  ///     sets the anchor's `cached_value` to `#SPILL!`, registers no region,
  ///     and returns `false`. Pre-existing literals and sheet metadata are
  ///     preserved.
  ///   * On success, `cells` is deep-copied into the region (Text payloads
  ///     interned in `owned_strings`), reverse entries are written for each
  ///     phantom (the anchor itself is excluded from the reverse map), the
  ///     anchor's `cached_value` is set to `cells[0]`, and the function
  ///     returns `true`. The region keeps the details `element_details`
  ///     gives for its error elements after the anchor; they go with it.
  ///     A detail stored on a footprint cell other than the anchor is
  ///     dropped, so a phantom's detail is only ever the region's.
  ///   * A degenerate 1x1 region (`rows == cols == 1`) is accepted: no
  ///     phantoms are registered and only the anchor's `cached_value` is
  ///     written.
  ///   * Returns `false` (without side effect on the spill table) when
  ///     `rows == 0 || cols == 0`, when `cells.size() != rows * cols`, when
  ///     the footprint would overflow `kMaxRows` / `kMaxCols`, or when its
  ///     area exceeds `kMaxRangeExpansionCells` — the same ceiling the
  ///     evaluator's array allocator applies, restated here so a caller that
  ///     builds its payload some other way cannot hand the sheet a region
  ///     whose phantom enumeration would exhaust a 32-bit host.
  bool commit_spill(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows, std::uint32_t cols,
                    std::vector<Value> cells, SpillElementDetailSource element_details = {});

  /// Clears the spill region anchored at `(anchor_row, anchor_col)`.
  ///
  /// Removes every reverse-map entry for the region's phantoms and drops
  /// the by-anchor entry. Does not modify the anchor cell's
  /// `cached_value`; callers that want to overwrite the anchor (e.g. when
  /// the formula is being deleted) must do so separately.
  ///
  /// No-op when no region is anchored at `(anchor_row, anchor_col)`.
  void clear_spill(std::uint32_t anchor_row, std::uint32_t anchor_col) noexcept;

  /// Invalidates every dynamic-array spill region. Structural row/column
  /// edits use this before moving cells; the next recalculation recreates
  /// regions at their new coordinates.
  void clear_all_spills() noexcept;

  /// Adds a merge while holding the same sheet lock used by spill collision
  /// checks.  Reader/setup code may continue to use `mutable_merges()` when
  /// no concurrent evaluation is possible; workbook/UI mutations should use
  /// this method.
  void add_merge(MergeRange merge);

  /// Removes every merge intersecting `range`, returning copies of the
  /// rectangles actually erased. The operation is lock-aware so a concurrent
  /// spill check cannot observe a partially erased merge vector.
  std::vector<MergeRange> remove_merges_intersecting(MergeRange range);

  /// Removes one merge by insertion order. Returns false when `index` is out
  /// of range. When `removed` is non-null, it receives a copy of the erased
  /// rectangle. The operation is lock-aware.
  bool remove_merge_at(std::size_t index, MergeRange* removed = nullptr);

  /// Removes every merge and returns the number removed. The operation is
  /// lock-aware.
  std::size_t clear_merges();

  // ---------------------------------------------------------------------------
  // Pivot tables anchored on this sheet
  // ---------------------------------------------------------------------------
  //
  // A worksheet may host any number of pivot tables; each is owned via
  // `unique_ptr` so its address is stable for the lifetime of the sheet.
  // The OOXML reader populates this list at workbook-load time; the pivot
  // evaluator reads from it (anchor lookup, result-cache refresh) and
  // GETPIVOTDATA's lazy form drives an on-demand evaluation through it.

  /// Read-only access to the pivot tables anchored on this sheet, in
  /// document-discovery (insertion) order.
  const std::vector<std::unique_ptr<pivot::PivotTable>>& pivot_tables() const noexcept { return pivot_tables_; }

  /// Mutable access to the pivot table list. Exposed so the evaluator (or
  /// GETPIVOTDATA's on-demand refresh path) can reach the underlying
  /// `PivotTable` and refresh its cached `last_result_`. The list itself
  /// is rarely mutated post-load.
  std::vector<std::unique_ptr<pivot::PivotTable>>& mutable_pivot_tables() noexcept { return pivot_tables_; }

  /// Appends a pivot table anchored on this sheet. Ownership transfers to
  /// the sheet; the returned reference (via the unique_ptr) is stable
  /// because each table is heap-allocated. No validation is performed
  /// here; callers are responsible for ensuring the table's anchor is
  /// inside the sheet bounds and references a valid cache id.
  void add_pivot_table(std::unique_ptr<pivot::PivotTable> table);

  // ---------------------------------------------------------------------------
  // Conditional formats attached to this sheet
  // ---------------------------------------------------------------------------
  //
  // Each entry is one `<conditionalFormatting>` block from the OOXML sheet
  // part: an sqref union plus a list of rules. Stored by value (the model
  // is plain POD; no result cache, no stable-address requirement). The
  // OOXML reader populates this list at workbook-load time; the writer
  // round-trips it; the evaluator (future PR) walks it per-cell or per-
  // viewport to compute matches.

  /// Read-only access to the conditional-format blocks attached to this
  /// sheet, in document-discovery (insertion) order. Across blocks the
  /// rules' `priority` is workbook-global; consumers that need
  /// priority-ordered evaluation must merge across blocks themselves.
  const std::vector<cf::ConditionalFormat>& conditional_formats() const noexcept { return conditional_formats_; }

  /// Mutable access to the conditional-format list. Exposed so the OOXML
  /// reader (and the future editing API) can append, replace, or
  /// reorder blocks without an extra accessor pair per field.
  std::vector<cf::ConditionalFormat>& mutable_conditional_formats() noexcept { return conditional_formats_; }

  // ---------------------------------------------------------------------------
  // Merged cell rectangles
  // ---------------------------------------------------------------------------

  /// Read-only access to the merged-cell rectangles attached to this sheet.
  /// Populated by the OOXML reader; empty until the corresponding format
  /// support lands.
  const std::vector<MergeRange>& merges() const noexcept { return merges_; }

  /// Mutable access to the merged-cell rectangle list. Exposed so the
  /// OOXML reader and future editing API can append, replace, or reorder
  /// entries without an extra accessor pair per field.
  std::vector<MergeRange>& mutable_merges() noexcept { return merges_; }

  // ---------------------------------------------------------------------------
  // What-If data tables
  // ---------------------------------------------------------------------------

  /// The data tables of this sheet. Their result cells are literal cells in
  /// each table's `ref`; `Workbook` refuses writes into them and recomputes
  /// them on recalc.
  const std::vector<DataTable>& data_tables() const noexcept { return data_tables_; }

  /// Mutable access for the readers and the `Workbook` mutators, which keep
  /// the tables non-overlapping.
  std::vector<DataTable>& mutable_data_tables() noexcept { return data_tables_; }

  /// The shared-formula groups a calculated-column fill or an `.xlsx` load
  /// registered, in registration order; their `ref`s move with row and column edits, and
  /// their members are the cells marked `Cell::shared_formula_member`.
  const std::vector<SharedFormulaGroup>& shared_formula_groups() const noexcept { return shared_formula_groups_; }
  std::vector<SharedFormulaGroup>& mutable_shared_formula_groups() noexcept { return shared_formula_groups_; }

  /// The data table whose result range starts at `(row, col)`, or null: the
  /// cell the table's formula is stored on.
  const DataTable* data_table_anchored_at(std::uint32_t row, std::uint32_t col) const noexcept {
    for (const DataTable& table : data_tables_) {
      if (table.ref.first_row == row && table.ref.first_col == col) {
        return &table;
      }
    }
    return nullptr;
  }

  /// The data table whose result range contains `(row, col)`, or null.
  const DataTable* data_table_covering(std::uint32_t row, std::uint32_t col) const noexcept {
    for (const DataTable& table : data_tables_) {
      if (table.contains(row, col)) {
        return &table;
      }
    }
    return nullptr;
  }

  // ---------------------------------------------------------------------------
  // Hyperlinks
  // ---------------------------------------------------------------------------

  /// The sheet's hyperlinks in the order they were added (file order after a
  /// load). Several may cover the same cells, a repeated range from a file
  /// included.
  const std::vector<Hyperlink>& hyperlinks() const noexcept { return hyperlinks_; }

  /// The list itself, for the file readers and the positional insert, which
  /// keep every entry as given. Edits here write no cell format.
  std::vector<Hyperlink>& mutable_hyperlinks() noexcept { return hyperlinks_; }

  /// Replaces the first hyperlink on exactly `link`'s range in place, dropping
  /// any later one on that range, or appends `link` when there is none.
  void set_hyperlink(Hyperlink link);

  /// The first hyperlink in list order whose range contains `(row, col)`, or
  /// `nullptr`.
  const Hyperlink* hyperlink_at(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Removes every hyperlink intersecting `range`, each whole, and returns
  /// copies of the removed ones in list order.
  std::vector<Hyperlink> remove_hyperlinks_intersecting(MergeRange range);

  // ---------------------------------------------------------------------------
  // Cell comments
  // ---------------------------------------------------------------------------

  /// Read-only access to the cell comments attached to this sheet.
  /// Populated by the OOXML reader; empty until the corresponding format
  /// support lands.
  const std::vector<CellComment>& comments() const noexcept { return comments_; }

  /// Mutable access to the cell-comment list. Exposed so the OOXML reader
  /// and future editing API can append, replace, or reorder entries
  /// without an extra accessor pair per field.
  std::vector<CellComment>& mutable_comments() noexcept { return comments_; }

  /// Threaded comments in file order, each thread followed by its replies.
  /// A thread's legacy stub note is not in `comments()`. Edits go through
  /// the validating `Workbook` methods; the mutable accessor serves the reader.
  const std::vector<ThreadedComment>& threaded_comments() const noexcept { return threaded_comments_; }
  std::vector<ThreadedComment>& mutable_threaded_comments() noexcept { return threaded_comments_; }

  /// Sorted, de-duplicated `(row, col)` anchors of every note and thread.
  /// These are the cells the comment VML drawing carries a shape for.
  std::vector<std::pair<std::uint32_t, std::uint32_t>> comment_anchor_set() const;

  /// One `CommentShape` per anchor of `comment_anchor_set()`, in the same
  /// order. A thread's legacy stub note carries no visibility or box.
  std::vector<CommentShape> comment_shapes() const;

  /// The `<authors>` table of the source comments part, minus thread stubs.
  /// Kept so authors no remaining note names still survive a save.
  const std::vector<std::string>& comment_authors() const noexcept { return comment_authors_; }
  void set_comment_authors(std::vector<std::string> authors) { comment_authors_ = std::move(authors); }

  // ---------------------------------------------------------------------------
  // Data validations
  // ---------------------------------------------------------------------------

  /// Read-only access to the data-validation rules attached to this sheet.
  /// Populated by the OOXML reader; empty until the corresponding format
  /// support lands.
  const std::vector<DataValidation>& validations() const noexcept { return validations_; }

  /// Mutable access to the data-validation list. Exposed so the OOXML
  /// reader and future editing API can append, replace, or reorder
  /// entries without an extra accessor pair per field.
  std::vector<DataValidation>& mutable_validations() noexcept { return validations_; }

  /// `<dataValidations>` attributes other than `count` (`disablePrompts`,
  /// `xWindow`, `yWindow`) as escaped ` name="value"` pairs.
  const std::string& validations_extra_attrs() const noexcept { return validations_extra_attrs_; }
  void set_validations_extra_attrs(std::string attrs) { validations_extra_attrs_ = std::move(attrs); }

  // ---------------------------------------------------------------------------
  // Sheet protection (passive round-trip)
  // ---------------------------------------------------------------------------

  /// Read-only access to the sheet's `<sheetProtection>` flags.
  /// Populated by the OOXML reader; an absent element leaves
  /// `enabled = false` and every other field at its default. The
  /// engine does not enforce locks at evaluation time — these flags
  /// are surfaced for the host UI's "Protect Sheet" dialog.
  const SheetProtection& protection() const noexcept { return protection_; }

  /// Mutable access to the sheet's protection flags. Exposed so the
  /// OOXML reader and the C ABI mutator can populate fields without an
  /// extra accessor pair per attribute.
  SheetProtection& mutable_protection() noexcept { return protection_; }

  // ---------------------------------------------------------------------------
  // Sheet view state
  // ---------------------------------------------------------------------------

  /// Read-only access to the sheet's view state (zoom, frozen panes, tab
  /// visibility). Populated by the OOXML reader; carries default values
  /// until the corresponding format support lands.
  const SheetView& view() const noexcept { return view_; }

  /// Mutable access to the sheet's view state. Exposed so the OOXML
  /// reader and future editing API can update view fields without an
  /// extra accessor pair per field.
  SheetView& mutable_view() noexcept { return view_; }

  // ---------------------------------------------------------------------------
  // Sheet layout (column spans + row overrides)
  // ---------------------------------------------------------------------------

  /// Read-only access to the sheet's layout overrides. Populated by the
  /// OOXML reader; empty until the corresponding format support lands.
  const SheetLayout& layout() const noexcept { return layout_; }

  /// Mutable access to the sheet's layout overrides. Exposed so the
  /// OOXML reader and future editing API can append, replace, or
  /// reorder entries without an extra accessor pair per field.
  SheetLayout& mutable_layout() noexcept { return layout_; }

  /// Read-only access to the sheet's `<sheetFormatPr>` default metrics
  /// (default column width / row height). Populated by the OOXML
  /// reader; carries struct defaults when the element is absent.
  const SheetFormatDefaults& format_defaults() const noexcept { return format_defaults_; }

  /// Mutable access to the sheet's `<sheetFormatPr>` default metrics.
  /// Exposed so the OOXML reader can populate fields without an extra
  /// accessor pair per attribute.
  SheetFormatDefaults& mutable_format_defaults() noexcept { return format_defaults_; }

  /// Read-only access to raw print/page setup metadata captured by the
  /// OOXML reader.
  const SheetPrintSettings& print_settings() const noexcept { return print_settings_; }

  /// Mutable access for the OOXML reader.
  SheetPrintSettings& mutable_print_settings() noexcept { return print_settings_; }

  /// A chartsheet's protection; nullopt when it is not protected.
  const std::optional<ChartsheetProtection>& chartsheet_protection() const noexcept { return chartsheet_protection_; }

  /// Sets or, with nullopt, clears a chartsheet's protection.
  void set_chartsheet_protection(std::optional<ChartsheetProtection> protection) {
    chartsheet_protection_ = std::move(protection);
  }

  /// Retention is verbatim except where a row/column edit moves the cells a
  /// child names, by the rules in `io/worksheet_child_refs.h`.
  const WorksheetRawExtensions& raw_extensions() const noexcept { return raw_extensions_; }
  WorksheetRawExtensions& mutable_raw_extensions() noexcept { return raw_extensions_; }

  /// The `sheetId` the source workbook gave this sheet, which retained
  /// parts (slicer and timeline caches) cite as `tabId`; 0 when none.
  std::uint32_t source_sheet_id() const noexcept { return source_sheet_id_; }
  void set_source_sheet_id(std::uint32_t id) noexcept { source_sheet_id_ = id; }

  /// Package-relative path of the DrawingML part (`xl/drawings/drawingN.xml`)
  /// this sheet references via `<drawing r:id="...">`, or empty when the
  /// sheet anchors no drawing. Populated by the OOXML reader; the part
  /// body, its rels, and any anchored media round-trip through the
  /// workbook's passthrough parts. The writer re-emits both the
  /// `<drawing>` element and the sheet-rels relationship, minting a fresh
  /// rId, so the drawing stays reachable in the package graph.
  const std::string& drawing_rel_target() const noexcept { return drawing_rel_target_; }

  /// Sets the sheet's DrawingML part path. Plain metadata; no lifecycle
  /// or recalc interaction.
  void set_drawing_rel_target(std::string target) { drawing_rel_target_ = std::move(target); }

  /// Next drawing object id this session hands out on the sheet; Excel numbers
  /// from 2. Not saved: a loaded sheet starts over at 2.
  std::uint32_t next_drawing_id() const noexcept { return next_drawing_id_; }
  void set_next_drawing_id(std::uint32_t id) noexcept { next_drawing_id_ = id; }

  /// Package-relative path of this sheet's legacy comment VML drawing, or
  /// empty for a newly-created comment collection. It is distinct from the
  /// DrawingML target above and lets comment shapes survive sheet reordering.
  const std::string& comment_vml_path() const noexcept { return comment_vml_path_; }
  void set_comment_vml_path(std::string path) { comment_vml_path_ = std::move(path); }

  /// `comment_shapes()` as it stood when the VML at `comment_vml_path()`
  /// was read. The writer re-emits that VML verbatim only while the shapes
  /// still match, and regenerates it from the model otherwise.
  const std::vector<CommentShape>& comment_vml_shapes() const noexcept { return comment_vml_shapes_; }
  void set_comment_vml_shapes(std::vector<CommentShape> shapes) { comment_vml_shapes_ = std::move(shapes); }

  /// The non-note shapes and shape types of the source comment VML (form
  /// controls such as checkboxes and buttons), kept verbatim so a
  /// regenerated drawing still carries them.
  const std::string& comment_vml_extra_xml() const noexcept { return comment_vml_extra_xml_; }
  void set_comment_vml_extra_xml(std::string xml) { comment_vml_extra_xml_ = std::move(xml); }

  /// Relationships from this worksheet's `.rels` part that Formulon does
  /// not otherwise model (OLE objects, controls, slicers, and so on).
  /// Their target parts travel through Workbook passthrough storage; keeping
  /// the original rIds lets raw worksheet XML which refers to them remain
  /// connected after a round trip.
  const std::vector<UnknownRelationship>& unknown_relationships() const noexcept { return unknown_relationships_; }
  void set_unknown_relationships(std::vector<UnknownRelationship> relationships) {
    unknown_relationships_ = std::move(relationships);
  }

  /// The sheet AutoFilter, or nullptr. May be opaque (`is_opaque()`). The
  /// setters are plain metadata: the `Workbook` setters also maintain
  /// `_FilterDatabase` and dirty state.
  const AutoFilter* auto_filter() const noexcept { return auto_filter_.get(); }
  bool has_auto_filter() const noexcept { return !auto_filter_.empty(); }
  void set_auto_filter(AutoFilter filter) { auto_filter_.set(std::move(filter)); }
  void clear_auto_filter_model() noexcept { auto_filter_.reset(); }

  /// Raw worksheet-level `<extLst>` element captured from the worksheet,
  /// or empty. Excel stores the *data* for several 2010+ extensions here —
  /// most importantly the `x14:conditionalFormattings` block holding
  /// DataBar negative-fill / axis / gradient / direction, linked back to
  /// the legacy `cfRule` by an `x14:id` GUID. The engine does not model
  /// these extensions; the block round-trips verbatim so the extended
  /// formatting survives a save cycle. Re-emitted at the worksheet tail
  /// (after `<tableParts>`) per ECMA-376 element order.
  ///
  /// A workbook row/column edit moves every `<xm:sqref>` and `<xm:f>`
  /// inside it (x14 CF ranges, sparkline locations and sources, x14
  /// validations) by the rules the modelled structures follow, and removes
  /// a sparkline or x14 block whose range it deletes.
  const std::string& ext_lst_xml() const noexcept { return ext_lst_xml_; }

  /// Sets the raw worksheet-level `<extLst>` element. Plain metadata.
  void set_ext_lst_xml(std::string xml) {
    ext_lst_xml_ = std::move(xml);
    ext_lst_parse_.reset();
  }

  /// A parse of `ext_lst_xml()` kept by the reader that made it (the sparkline groups); empty until one runs. Its
  /// type belongs to that reader. `set_ext_lst_xml`, the only writer of the list, drops it, and a copy shares it with
  /// the text it copies.
  std::shared_ptr<const void>& ext_lst_parse() const noexcept { return ext_lst_parse_; }

  /// Session ids of the sparkline groups in `ext_lst_xml()`, in document
  /// order (see `utils/runtime_id.h`). May be shorter than the group list:
  /// `Workbook::sparkline_group_runtime_id` lengthens it, and an edit that
  /// drops a group erases that group's slot.
  std::vector<RuntimeId>& sparkline_group_ids() const noexcept { return sparkline_group_ids_; }

  /// Extra namespace declarations (and `mc:Ignorable`) captured from the
  /// source `<worksheet>` root, serialised as ` name="value"` attribute
  /// pairs, excluding the default `xmlns` / `xmlns:r`. Re-emitted on the
  /// writer's `<worksheet>` root so namespaced attributes carried inside a
  /// raw worksheet capture (e.g. `x14ac:*` in a `<sheetPr>` fragment)
  /// resolve to a declared prefix — mirrors the workbook-root handling.
  const std::string& root_extra_ns_attrs() const noexcept { return root_extra_ns_attrs_; }
  void set_root_extra_ns_attrs(std::string attrs) { root_extra_ns_attrs_ = std::move(attrs); }

  /// Verbatim `.xlsb` worksheet-tail records; empty for a sheet that did not
  /// come from a binary package. See `XlsbSheetTail` for what they carry and
  /// what verbatim retention does not do.
  const XlsbSheetTail& xlsb_tail() const noexcept { return xlsb_tail_; }
  void set_xlsb_tail(XlsbSheetTail tail) { xlsb_tail_ = std::move(tail); }

  // ---------------------------------------------------------------------------
  // Row / column structural edits
  // ---------------------------------------------------------------------------
  //
  // Sheet-local migration of cell storage and integer-coordinate
  // metadata (merges, hyperlinks, comments, data-validation ranges) for
  // a row or column insert / delete. The workbook orchestrates the wider
  // operation: it walks every sheet and rewrites cross-sheet formula
  // text via the AST shifter, then calls these methods on the affected
  // sheet to migrate the local data.
  //
  // `row` / `col` is the 0-based index where the edit begins. `count`
  // must be `>= 1`. Cells that would land past `kMaxRows` / `kMaxCols`
  // on an insert are dropped wholesale; cells inside the deleted
  // interval on a delete are dropped wholesale. Metadata anchored on
  // dropped cells is also removed; metadata anchored on shifted cells
  // is rewritten in place.

  /// Inserts `count` rows at `row`. Cells at `row` and beyond shift down.
  void insert_rows(std::uint32_t row, std::uint32_t count);

  /// Deletes `count` rows starting at `row`. Cells in `[row, row+count)`
  /// are dropped; cells past the deletion shift up.
  void delete_rows(std::uint32_t row, std::uint32_t count);

  /// Inserts `count` columns at `col`. Cells at `col` and beyond
  /// (within every populated row) shift right.
  void insert_cols(std::uint32_t col, std::uint32_t count);

  /// Deletes `count` columns starting at `col`. Cells in
  /// `[col, col+count)` are dropped; cells past the deletion shift left.
  void delete_cols(std::uint32_t col, std::uint32_t count);

  /// Insert Cells / Delete Cells: moves the cells of `edit`'s band (which
  /// must be set) from its edge on, and every sheet-attached structure by
  /// the band rules (`BandFit`). Row and column layout and page breaks stay;
  /// an inserted cell takes the XF of the cell above (row axis) or to the left.
  void edit_cells_in_band(const StructuralEdit& edit);

  /// Rotates the cells of rows `first_row`..`last_row` (`first_row < last_row`) inside the columns of `band`, in the
  /// direction `rotation`: one end row moves to the other end and every other window row steps one row towards the
  /// end it leaves. Cells, style runs, notes, threaded comments, rich values, error details and data-table input
  /// cells follow their cells. Nothing outside the window moves; hyperlinks, conditional format and validation
  /// rules, row and column layout, merges, PivotTables, data-table blocks, shared-formula groups and the spill
  /// tables stay, and the workbook maps the links, rebuilds the rules and keeps the rest out of the window.
  void rotate_rows_in_band(std::uint32_t first_row, std::uint32_t last_row, Band band, RowRotation rotation);

  /// Pooled recalc layers. The calling thread holds the lock of every sheet
  /// of the workbook, in ascending sheet order, for the layer `layer` while
  /// its workers run: a worker inside a `PooledLayerScope` for that layer
  /// reads these sheets without the lock and never writes them, and every
  /// other thread waits for the layer to end.
  void hold_for_layer(const void* layer) const;
  /// Ends `hold_for_layer` on the thread that made it.
  void release_from_layer() const;

  /// Marks the current thread as a worker of `layer` for its lifetime.
  class PooledLayerScope {
   public:
    explicit PooledLayerScope(const void* layer) noexcept { sheet_lock::g_layer = layer; }
    ~PooledLayerScope() { sheet_lock::g_layer = nullptr; }
    PooledLayerScope(const PooledLayerScope&) = delete;
    PooledLayerScope& operator=(const PooledLayerScope&) = delete;
  };

 private:
  /// The lock a const observer takes, skipped on a worker of the pooled
  /// layer that holds this sheet. Every observer goes through it.
  class ReadLock {
   public:
    explicit ReadLock(const Sheet& sheet) noexcept;
    ~ReadLock() {
      if (mutex_ != nullptr) {
        mutex_->unlock();
      }
    }
    ReadLock(const ReadLock&) = delete;
    ReadLock& operator=(const ReadLock&) = delete;

   private:
    std::mutex* mutex_;
  };

  /// The lock a mutator takes. A pooled-layer worker never writes a sheet,
  /// so one that tries aborts rather than wait on the lock its caller holds.
  class WriteLock {
   public:
    explicit WriteLock(const Sheet& sheet) noexcept;
    ~WriteLock() { mutex_.unlock(); }
    WriteLock(const WriteLock&) = delete;
    WriteLock& operator=(const WriteLock&) = delete;

   private:
    std::mutex& mutex_;
  };

  /// Applies `edit` to every sheet-attached structure other than the cells
  /// themselves (which each public edit method moves first, since the cell
  /// storage differs per axis).
  ///
  /// The retained `ext_lst_xml_`, `xlsb_tail_` and `raw_extensions_` are
  /// deliberately absent: the sheet does not parse them. The workbook edit
  /// moves the coordinates inside them, since that needs the file-format
  /// readers. The AutoFilter moves through `shift_auto_filter`.
  void shift_sheet_metadata(const StructuralEdit& edit);

  /// Completes a row/column structural edit after its cell storage has moved.
  /// Caller must hold `spill_mutex_`.
  void finalize_structural_edit_locked(const StructuralEdit& edit);

  /// Gives the rows or columns an insert opened the style of the row above or
  /// the column to the left: the row / column style and every cell's XF. An
  /// insert at the first row or column has no neighbour and inherits nothing.
  /// A band insert gives each inserted cell the XF of its neighbour only.
  /// Caller must hold `spill_mutex_`.
  void inherit_inserted_formatting_locked(const StructuralEdit& edit);

  /// `cell_style_at` body; assumes `spill_mutex_` is held.
  std::optional<StyleSlot> cell_style_at_locked(std::uint32_t row, std::uint32_t col) const noexcept;

  /// `has_cell_or_style` body; assumes `spill_mutex_` is held.
  bool has_cell_or_style_locked(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Erases `row` when it holds neither stored cells nor style runs. Assumes
  /// `spill_mutex_` is held and that no reference into the row is in use.
  void erase_row_if_empty_locked(std::uint32_t row);

  /// The one run writer. A constant `map` covers the blank columns of
  /// `[first, end)` with runs of its xf; a table `map` remaps the run columns
  /// there. Every resulting xf-0 piece then survives only where the axis
  /// format is non-zero. Bumps the enumeration revision. Returns the runs the
  /// row gained. Assumes `spill_mutex_` is held.
  std::size_t apply_style_runs_locked(std::uint32_t row, std::uint32_t first, std::uint64_t end, const XfMap& map);

  /// Drops the xf-0 run columns of `[first, end)` in `cells` (row `row`) whose
  /// axis format is xf 0. Assumes `spill_mutex_` is held.
  void drop_unobservable_default_runs_locked(std::uint32_t row, RowCells& cells, std::uint32_t first,
                                             std::uint64_t end);

  /// `raise_used_row` body, the one writer of `used_rows_` besides a row
  /// insert. Assumes `spill_mutex_` is held.
  void raise_used_row_locked(std::uint32_t row) noexcept;

  /// `keep_used_rows` body. Assumes `spill_mutex_` is held.
  void keep_used_rows_locked() noexcept;

  /// The rows the layout, merges, notes and threads use now, counted from the
  /// first row. Assumes `spill_mutex_` is held.
  std::uint32_t rows_used_without_cells_locked() const noexcept;

  /// Removes the stored cell at `(row, col)` when it has no content, writing
  /// the format it owned back as a run. Call after the last use of any
  /// `Cell&` of the row. Assumes `spill_mutex_` is held.
  void demote_locked(std::uint32_t row, std::uint32_t col);

  /// Columns `cell_enumeration_col` walks for `row`, as merged half-open
  /// intervals. Assumes `spill_mutex_` is held.
  std::vector<std::pair<std::uint32_t, std::uint64_t>> enumeration_intervals_locked(std::uint32_t row) const;

  // ---------------------------------------------------------------------------
  // Non-locking spill/cell helpers (caller must already hold `spill_mutex_`).
  // ---------------------------------------------------------------------------
  //
  // The public `cell_at` / `clear_spill` / `spill_region_covering` methods each
  // acquire `spill_mutex_` and then delegate to the matching `_locked` body.
  // Because `spill_mutex_` is a non-recursive `std::mutex`, any caller that
  // already holds it (e.g. `commit_spill` scanning its footprint) must reach
  // the `_locked` variant directly to avoid self-deadlock.

  /// Writes a cached value and its owned Text backing to a stored Cell.
  /// Caller must hold `spill_mutex_`.
  void set_cell_cached_value_locked(Cell& slot, Value v);

  /// The body of `set_cell_cached_value`; `calculated` also clears `Cell::uncalculated_since_entry`.
  void write_cached_value(std::uint32_t row, std::uint32_t col, Value v, bool calculated);

  /// `cell_at` body; assumes `spill_mutex_` is held.
  const Cell* cell_at_locked(std::uint32_t row, std::uint32_t col) const noexcept;

  /// `clear_spill` body; assumes `spill_mutex_` is held.
  void clear_spill_locked(std::uint32_t anchor_row, std::uint32_t anchor_col) noexcept;

  /// `spill_region_covering` body; assumes `spill_mutex_` is held.
  const SpillRegion* spill_region_covering_locked(std::uint32_t row, std::uint32_t col) const noexcept;

  /// Number of stored cells and style-run columns inside the half-open
  /// rectangle `[row_begin, row_end) x [col_begin, col_end)`.
  /// Walks the stored rows or probes the rectangle's rows, whichever set is
  /// smaller, so a grid-axis-sized rectangle costs what the sheet stores
  /// rather than what the rectangle spans. Caller must hold `spill_mutex_`.
  std::size_t materialised_cells_in_rect_locked(std::uint32_t row_begin, std::uint64_t row_end, std::uint32_t col_begin,
                                                std::uint64_t col_end) const noexcept;

  /// The admission verdict of `probe_spill_footprint`; assumes `spill_mutex_` is held.
  SpillAdmission probe_spill_footprint_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                              std::uint32_t cols, std::uint64_t* scan_steps) const noexcept;

  /// `probe_spill_footprint` body: the verdict plus its cause. Assumes
  /// `spill_mutex_` is held.
  SpillProbe probe_with_cause_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                     std::uint32_t cols, std::uint64_t* scan_steps) const noexcept;

  /// Why an in-grid footprint the probe refused is blocked: `kMerged` when
  /// its first obstructed cell in row-major order lies in a merge, else
  /// `kOccupied`. Refusal path only. Assumes `spill_mutex_` is held.
  SpillCause first_blocker_cause_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                        std::uint32_t cols) const noexcept;

  /// `reject_spill_footprint` body; assumes `spill_mutex_` is held.
  void reject_spill_footprint_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint32_t rows,
                                     std::uint32_t cols, SpillCause cause);

  /// True when a stored cell other than the anchor is occupied anywhere in
  /// the half-open rectangle `[anchor_row, row_end) x [anchor_col, col_end)`.
  /// Walks the stored rows or probes the rectangle's rows, whichever set is
  /// smaller, so the cost follows the sheet's contents rather than the
  /// rectangle's area. Adds one unit of work per row visited or probed and
  /// per cell inspected to `*scan_steps` when it is non-null. Caller must
  /// hold `spill_mutex_`.
  bool footprint_holds_occupied_cell_locked(std::uint32_t anchor_row, std::uint32_t anchor_col, std::uint64_t row_end,
                                            std::uint64_t col_end, std::uint64_t* scan_steps) const noexcept;

  /// Clears committed spill regions but preserves blocked-footprint records.
  /// Structural row/column edits use this before remapping pending anchors;
  /// public `clear_all_spills()` also drops the blocked records.
  void clear_committed_spills_locked() noexcept;

  /// Remaps blocked-footprint anchors through one structural row/column edit;
  /// under a band, an anchor outside it stays. Caller must hold `spill_mutex_`.
  void shift_blocked_spills_locked(const StructuralEdit& edit);

  /// Clears the spill region a write at `(row, col)` displaces, the cell's
  /// rich value and its shared-formula membership, and returns the cell slot,
  /// creating it. Every value and formula write goes through here. Caller
  /// must hold `spill_mutex_`.
  Cell& ensure_overwritten_cell_locked(std::uint32_t row, std::uint32_t col);

  /// `clear_rich_value` body. Caller must hold `spill_mutex_`.
  void clear_rich_value_locked(std::uint32_t row, std::uint32_t col);

  /// Drops the rich value of `(row, col)` unless the cached value `v` it is
  /// about to take is #VALUE!, the form a rich value's cell stores. Caller
  /// must hold `spill_mutex_`.
  void clear_rich_value_for_cached_locked(std::uint32_t row, std::uint32_t col, const Value& v);

  /// Records whether `(row, col)` holds formula text in `formula_cells_`.
  /// Caller must hold `spill_mutex_`.
  void index_formula_cell_locked(std::uint32_t row, std::uint32_t col, bool has_formula);

  /// Queues `(row, col)` for re-listing in a built mention index; past one queued cell per formula cell the index is
  /// dropped instead. Caller must hold `spill_mutex_`.
  void requeue_formula_mentions_locked(std::uint32_t row, std::uint32_t col);

  /// Rebuilds `formula_cells_` from `rows_`. Caller must hold `spill_mutex_`.
  void rebuild_formula_index_locked();

  /// Moves the keys of `formula_cells_` that `edit` moves, after `rows_` moved by the same cell rule
  /// (`shift_cell`), and drops those it removes. Caller must hold `spill_mutex_`.
  void shift_formula_index_locked(const StructuralEdit& edit);

  /// Member-wise copy used by `clone_as`; the `sheet_copy` members apply their
  /// own copy rule. Caller must hold `spill_mutex_` of `other`.
  Sheet(const Sheet& other);

  // Copied by `Sheet(const Sheet&)`; a member that must not carry over is
  // reset in `clone_as`.
  std::string name_;
  // Non-empty only for chartsheets / dialog sheets / macro sheets and other
  // non-worksheet OOXML sheet types. Their XML and descendant parts are raw
  // passthrough payloads; these two fields preserve the workbook-level link.
  std::string opaque_ooxml_part_path_;
  std::string opaque_ooxml_relationship_type_;
  sheet_copy::RowStore rows_;
  bool may_have_format_runs_ = false;
  // Every coordinate of `rows_` whose cell has formula text, keyed
  // `(col << 32) | row` so a rectangle query walks one ordered row interval
  // per column. Guarded by `spill_mutex_` together with `rows_`.
  std::set<std::uint64_t> formula_cells_;
  // Name mentions of the cells in `formula_cells_`, null until the first lookup. Guarded by `spill_mutex_`.
  sheet_copy::MentionIndexPtr formula_mentions_;
  // Rows from the first through the last one used so far, never lowered. Cell
  // writes raise it at once, other uses when they go (`keep_used_rows`).
  // Guarded by `spill_mutex_`.
  std::uint32_t used_rows_ = 0;
  // Bumped by every mutator while `spill_mutex_` is held, but read without
  // it (see `cell_enumeration_revision()`), so the type carries the
  // synchronisation the accessor cannot.
  EnumerationRevision cell_enumeration_revision_;
  // Lazily allocated: most sheets do not host any spill regions, so the
  // table is only materialised on the first `commit_spill` call.
  sheet_copy::SpillTablePtr spill_table_;
  // Guards `spill_table_`, `rows_` and the other cell-level stores against
  // concurrent access. Lock order, stated in full in `eval/recalc_engine.h`:
  // `RecalcEngine::mutex_` -> every sheet's `spill_mutex_` in ascending sheet
  // order. A thread holding one never takes the engine mutex, the defined-name
  // index mutex or another sheet's lock. Every observer takes it through
  // `ReadLock` and every mutator through `WriteLock`; during a pooled recalc
  // layer the calling thread holds it (`hold_for_layer`) and the layer's
  // workers read without it. The two accessors that take no lock are
  // `rows()`, which hands the guarded map straight to the caller under the
  // precondition stated there, and `cell_enumeration_revision()`, whose
  // counter carries its own atomicity. Heap ownership makes the lock movable
  // with its sheet, so Sheet's out-of-line defaulted move members cannot omit
  // future metadata fields.
  mutable sheet_copy::FreshMutex spill_mutex_;
  // Pivot tables anchored on this sheet. Empty by default; populated by
  // the OOXML reader at workbook-load time. Heap-owned so addresses stay
  // stable across vector reallocations.
  sheet_copy::PivotList pivot_tables_;
  // Conditional-format blocks attached to this sheet. Empty by default;
  // populated by the OOXML reader from `<conditionalFormatting>` blocks.
  std::vector<cf::ConditionalFormat> conditional_formats_;
  // Merge ranges from `<mergeCells>`. Empty by default; populated by the
  // OOXML reader and round-tripped through the writer.
  std::vector<MergeRange> merges_;
  // Rectangles of the workbook's tables on this sheet, kept by the workbook
  // for spill admission. Guarded by `spill_mutex_`.
  std::vector<MergeRange> table_spill_barriers_;
  // Rich error details sorted by (row, col); a copied sheet keeps them.
  // Guarded by `spill_mutex_`; the count mirrors its size for the lock-free checks.
  std::vector<std::pair<CellAddress, CellErrorDetail>> error_details_;
  sheet_copy::GuardedCount error_detail_count_;
  // Mirrors the spill table's element-detail total for the lock-free checks; `clone_as` resets it.
  sheet_copy::GuardedCount spill_element_detail_count_;
  // Opaque rich values sorted by (row, col); a copied sheet keeps them.
  // Guarded by `spill_mutex_`; the count mirrors its size.
  std::vector<CellRichValue> rich_values_;
  sheet_copy::GuardedCount rich_value_count_;
  // What-If data tables (`<f t="dataTable">`), shifted with row/column edits.
  std::vector<DataTable> data_tables_;
  // See `shared_formula_groups()`.
  std::vector<SharedFormulaGroup> shared_formula_groups_;
  // Hyperlinks from `<hyperlinks>` plus the sheet's rels file. Empty by default.
  std::vector<Hyperlink> hyperlinks_;
  // Per-cell text comments aggregated from `xl/comments<N>.xml`. Empty by default.
  std::vector<CellComment> comments_;
  // Threaded comments from `xl/threadedComments/threadedComment<N>.xml`.
  std::vector<ThreadedComment> threaded_comments_;
  // `<dataValidations>` blocks. Empty by default.
  std::vector<DataValidation> validations_;
  std::string validations_extra_attrs_;
  // `<sheetProtection>` flags. `protection_.enabled = false` by
  // default; the writer emits no element when the field stays at its
  // default-constructed state.
  SheetProtection protection_;
  // Per-sheet view state (zoom, frozen panes, tab visibility). Defaults
  // are populated inline; the OOXML reader overwrites them when present.
  SheetView view_;
  // Per-sheet layout overrides (column spans + row overrides). Empty by
  // default; populated by the OOXML reader from `<cols>` / `<row>` entries.
  SheetLayout layout_;
  // Default column width / row height from `<sheetFormatPr>`. Carries
  // struct defaults when the element is absent.
  SheetFormatDefaults format_defaults_;
  // Raw print/page setup metadata and its optional printerSettings rel.
  SheetPrintSettings print_settings_;
  // A chartsheet's `<sheetProtection>`; nullopt when unprotected.
  std::optional<ChartsheetProtection> chartsheet_protection_;
  // Raw worksheet children not represented by the editing/evaluation model.
  WorksheetRawExtensions raw_extensions_;
  std::uint32_t source_sheet_id_ = 0;
  // Package-relative path of the DrawingML part referenced by
  // `<drawing r:id>`, or empty. The part itself round-trips via the
  // workbook's passthrough parts.
  std::string drawing_rel_target_;
  std::uint32_t next_drawing_id_ = 2;
  // Package-relative VML drawing paired with this sheet's comments. The
  // writer may assign a new output filename, but uses this path to find the
  // original bytes in passthrough storage.
  std::string comment_vml_path_;
  // Comment shapes the source VML at `comment_vml_path_` was read with.
  std::vector<CommentShape> comment_vml_shapes_;
  std::string comment_vml_extra_xml_;
  std::vector<std::string> comment_authors_;
  // Unmodelled entries from `xl/worksheets/_rels/sheetN.xml.rels`.
  std::vector<UnknownRelationship> unknown_relationships_;
  // Sheet AutoFilter, or empty.
  AutoFilterSlot auto_filter_;
  // Raw worksheet-level `<extLst>` element (x14 conditional-formatting
  // data etc.), or empty. Round-trips verbatim.
  std::string ext_lst_xml_;
  // See `sparkline_group_ids()`; a copied sheet's entries start unassigned.
  mutable std::vector<RuntimeId> sparkline_group_ids_;
  // See `ext_lst_parse()`. Never dereferenced here; io::sheet_sparkline_groups is its only reader and casts it.
  mutable std::shared_ptr<const void> ext_lst_parse_;
  // Extra `<worksheet>` root namespace declarations captured for verbatim
  // re-emission so namespaced attributes in raw captures resolve. Empty by
  // default.
  std::string root_extra_ns_attrs_;
  // Verbatim `.xlsb` worksheet-tail records, or empty for a sheet that did
  // not come from a binary package.
  XlsbSheetTail xlsb_tail_;
};

}  // namespace formulon

#endif  // FORMULON_SHEET_H_
