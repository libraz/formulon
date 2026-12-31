//
// Out-of-line implementation of the sparse cell store
// owned by `Sheet`. See `sheet.h` for the storage-layer and spill API contracts.

#include "sheet.h"

#include <algorithm>
#include <atomic>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_types.h"
#include "phonetic.h"
#include "pivot/pivot_table.h"
#include "sheet_spill_table.h"
#include "utils/arena.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"
#include "value.h"

namespace formulon {

namespace {

/// Anchor of the committed or blocked spill that a cell write at `(row, col)`
/// displaces: the cell's own anchor entry, else the region covering it.
std::optional<CellAddress> spill_displaced_by_write(const SpillTable* table, std::uint32_t row, std::uint32_t col) {
  if (table == nullptr) {
    return std::nullopt;
  }
  const CellAddress address{row, col};
  if (table->by_anchor.find(address) != table->by_anchor.end() ||
      table->blocked_by_anchor.find(address) != table->blocked_by_anchor.end()) {
    return address;
  }
  if (const SpillRegion* covering = find_region_covering(*table, row, col); covering != nullptr) {
    return CellAddress{covering->anchor_row, covering->anchor_col};
  }
  return std::nullopt;
}

/// Drops the furigana and the formatted runs the previous value carried.
void clear_text_annotations(Cell& slot) {
  slot.text_runs.reset();
  slot.phonetic_props = PhoneticProperties{};
  slot.phonetic_present = false;
}

/// Turns `slot` into a literal: drops the formula and the annotations the
/// previous value carried.
void reset_to_literal(Cell& slot) {
  slot.formula_text.clear();
  slot.tree.reset();
  slot.dynamic_array = false;
  slot.array_block_cols = 0U;
  slot.array_block_rows = 0U;
  clear_text_annotations(slot);
}

/// The stored cell at `(row, col)` when it holds a formula, else null.
Cell* find_formula_cell(std::unordered_map<std::uint32_t, RowCells>& rows, std::uint32_t row, std::uint32_t col) {
  const auto row_it = rows.find(row);
  if (row_it == rows.end()) {
    return nullptr;
  }
  Cell* cell = row_it->second.find(col);
  return cell != nullptr && !cell->formula_text.empty() ? cell : nullptr;
}

/// Removes the items `matches` accepts and returns them in their original
/// order; the survivors keep theirs.
template <class T, class Pred>
std::vector<T> extract_matching(std::vector<T>& items, Pred matches) {
  std::vector<T> removed;
  auto write = items.begin();
  for (auto read = items.begin(); read != items.end(); ++read) {
    if (!matches(*read)) {
      if (write != read) {
        *write = std::move(*read);
      }
      ++write;
      continue;
    }
    removed.push_back(std::move(*read));
  }
  items.erase(write, items.end());
  return removed;
}

}  // namespace

// ---------------------------------------------------------------------------
// Special members (must be defined where SpillTable is complete; the copy
// constructor is in sheet_clone.cpp).
// ---------------------------------------------------------------------------

Sheet::Sheet(std::string name) : name_(std::move(name)) {}

// Defaulting these out-of-line keeps the incomplete SpillTable deleter out of
// the header while ensuring new Sheet metadata participates in moves without
// a hand-maintained member list.
Sheet::Sheet(Sheet&&) noexcept = default;
Sheet& Sheet::operator=(Sheet&&) noexcept = default;

Sheet::~Sheet() = default;

SheetKind Sheet::kind() const noexcept {
  if (!is_opaque_ooxml_sheet()) {
    return SheetKind::kWorksheet;
  }
  const std::string_view type = opaque_ooxml_relationship_type_;
  if (strings::ends_with(type, "/chartsheet")) {
    return SheetKind::kChartsheet;
  }
  if (strings::ends_with(type, "/dialogsheet")) {
    return SheetKind::kDialogsheet;
  }
  if (strings::ends_with(type, "/xlMacrosheet") || strings::ends_with(type, "/xlIntlMacrosheet")) {
    return SheetKind::kMacrosheet;
  }
  return SheetKind::kOther;
}

Sheet::ReadLock::ReadLock(const Sheet& sheet) noexcept : mutex_(&sheet.spill_mutex_->mutex) {
  if (const void* layer = sheet_lock::g_layer; layer != nullptr) {
    if (sheet.spill_mutex_->layer.load(std::memory_order_relaxed) == layer) {
      mutex_ = nullptr;
      return;
    }
    assert(false && "a pooled recalc worker reads a sheet its layer does not hold");
  }
  mutex_->lock();
}

Sheet::WriteLock::WriteLock(const Sheet& sheet) noexcept : mutex_(sheet.spill_mutex_->mutex) {
  if (sheet_lock::g_layer != nullptr) {
    std::abort();
  }
  mutex_.lock();
}

void Sheet::hold_for_layer(const void* layer) const {
  spill_mutex_->mutex.lock();
  spill_mutex_->layer.store(layer, std::memory_order_relaxed);
}

void Sheet::release_from_layer() const {
  spill_mutex_->layer.store(nullptr, std::memory_order_relaxed);
  spill_mutex_->mutex.unlock();
}

void Sheet::add_pivot_table(std::unique_ptr<pivot::PivotTable> table) {
  if (table == nullptr) {
    return;
  }
  pivot_tables_.push_back(std::move(table));
}

namespace {

// (row << 32 | col): packed keys sort in the same order as the pairs.
std::uint64_t packed_cell_key(std::uint32_t row, std::uint32_t col) noexcept {
  return (static_cast<std::uint64_t>(row) << 32U) | col;
}

// Indices of `keys` in ascending key order.
std::vector<std::uint32_t> sorted_key_order(const std::vector<std::uint64_t>& keys) {
  std::vector<std::uint32_t> order;
  sorted_index_order_ascending(order, keys);
  return order;
}

}  // namespace

std::vector<std::pair<std::uint32_t, std::uint32_t>> Sheet::comment_anchor_set() const {
  std::vector<std::uint64_t> keys;
  keys.reserve(comments_.size() + threaded_comments_.size());
  for (const CellComment& c : comments_) {
    keys.push_back(packed_cell_key(c.row, c.col));
  }
  for (const ThreadedComment& c : threaded_comments_) {
    keys.push_back(packed_cell_key(c.row, c.col));
  }
  const std::vector<std::uint32_t> order = sorted_key_order(keys);
  std::vector<std::pair<std::uint32_t, std::uint32_t>> anchors;
  anchors.reserve(order.size());
  for (std::size_t i = 0; i < order.size(); ++i) {
    const std::uint64_t k = keys[order[i]];
    if (i == 0 || k != keys[order[i - 1U]]) {
      anchors.emplace_back(static_cast<std::uint32_t>(k >> 32U), static_cast<std::uint32_t>(k));
    }
  }
  return anchors;
}

std::vector<CommentShape> Sheet::comment_shapes() const {
  std::vector<CommentShape> shapes;
  const auto anchors = comment_anchor_set();
  shapes.reserve(anchors.size());
  // Comments ordered by packed (row, col); equal keys keep their input order,
  // so the lower bound of an anchor is its first comment.
  std::vector<std::uint64_t> keys;
  keys.reserve(comments_.size());
  for (const CellComment& c : comments_) {
    keys.push_back(packed_cell_key(c.row, c.col));
  }
  const std::vector<std::uint32_t> order = sorted_key_order(keys);
  for (const auto& [row, col] : anchors) {
    CommentShape shape;
    shape.row = row;
    shape.col = col;
    const std::uint64_t key = packed_cell_key(row, col);
    const auto at = std::lower_bound(order.begin(), order.end(), key,
                                     [&keys](std::uint32_t index, std::uint64_t k) { return keys[index] < k; });
    if (at != order.end() && keys[*at] == key) {
      const CellComment& c = comments_[*at];
      shape.visible = c.visible;
      shape.has_box = c.has_box;
      shape.box = c.box;
      shape.xml = c.vml_shape;
    }
    shapes.push_back(std::move(shape));
  }
  return shapes;
}

Cell& Sheet::ensure_overwritten_cell_locked(std::uint32_t row, std::uint32_t col) {
  // A write can replace either a spill anchor or a phantom; the whole region
  // must disappear before storage is updated.
  if (const std::optional<CellAddress> anchor = spill_displaced_by_write(spill_table_.get(), row, col)) {
    clear_spill_locked(anchor->row, anchor->col);
  }
  clear_rich_value_locked(row, col);
  Cell& slot = rows_[row].ensure(col);
  slot.shared_formula_member = false;
  slot.uncalculated_since_entry = false;
  return slot;
}

void Sheet::set_cell_value(std::uint32_t row, std::uint32_t col, Value v) {
  // Bounds checks are advisory: callers above this layer (parser, OOXML
  // reader) own coordinate validation. A debug assert catches programming
  // errors without imposing a release-mode branch.
  assert(row < kMaxRows && col < kMaxCols);
  v = contain_escape(v).without_error_handle();

  const WriteLock guard(*this);

  Cell& slot = ensure_overwritten_cell_locked(row, col);
  reset_to_literal(slot);
  slot.cached_value = v;
  if (!v.is_text()) {
    slot.cached_text_owned.reset();
  }
  index_formula_cell_locked(row, col, false);
  cell_enumeration_revision_.bump();
  if (v.is_blank()) {
    demote_locked(row, col);
  } else {
    raise_used_row_locked(row);
  }
}

void Sheet::set_cell_text(std::uint32_t row, std::uint32_t col, std::string_view text) {
  assert(row < kMaxRows && col < kMaxCols);

  const WriteLock guard(*this);
  Cell& slot = ensure_overwritten_cell_locked(row, col);
  reset_to_literal(slot);
  set_cell_cached_value_locked(slot, Value::text(text));
  index_formula_cell_locked(row, col, false);
  cell_enumeration_revision_.bump();
  raise_used_row_locked(row);
}

void Sheet::set_cell_formula(std::uint32_t row, std::uint32_t col, std::string formula,
                             std::unique_ptr<FormulaTree> tree) {
  assert(row < kMaxRows && col < kMaxCols);

  const WriteLock guard(*this);

  Cell& slot = ensure_overwritten_cell_locked(row, col);
  slot.formula_text = std::move(formula);
  slot.tree = slot.formula_text.empty() ? nullptr : std::move(tree);
  clear_text_annotations(slot);
  slot.cached_value = Value::blank();
  slot.cached_text_owned.reset();
  const bool has_formula = !slot.formula_text.empty();
  index_formula_cell_locked(row, col, has_formula);
  cell_enumeration_revision_.bump();
  if (!has_formula) {
    demote_locked(row, col);
  } else {
    raise_used_row_locked(row);
  }
}

void Sheet::set_cell_dynamic_array(std::uint32_t row, std::uint32_t col, bool dynamic) {
  const WriteLock guard(*this);
  if (Cell* cell = find_formula_cell(rows_, row, col); cell != nullptr) {
    cell->dynamic_array = dynamic;
  }
}

void Sheet::set_cell_array_block(std::uint32_t row, std::uint32_t col, std::uint32_t rows, std::uint32_t cols) {
  const WriteLock guard(*this);
  if (Cell* cell = find_formula_cell(rows_, row, col); cell != nullptr) {
    cell->array_block_rows = cols == 0U ? 0U : rows;
    cell->array_block_cols = static_cast<std::uint16_t>(rows == 0U ? 0U : cols);
  }
}

void Sheet::set_cell_shared_formula_member(std::uint32_t row, std::uint32_t col) {
  const WriteLock guard(*this);
  if (Cell* cell = find_formula_cell(rows_, row, col); cell != nullptr) {
    cell->shared_formula_member = true;
  }
}

void Sheet::set_cell_uncalculated_since_entry(std::uint32_t row, std::uint32_t col, bool uncalculated) {
  const WriteLock guard(*this);
  if (Cell* cell = find_formula_cell(rows_, row, col); cell != nullptr) {
    cell->uncalculated_since_entry = uncalculated;
  }
}

void Sheet::set_cell_formula_text(std::uint32_t row, std::uint32_t col, std::string formula,
                                  std::unique_ptr<FormulaTree> tree) {
  const WriteLock guard(*this);
  if (Cell* cell = find_formula_cell(rows_, row, col); cell != nullptr && !formula.empty()) {
    cell->formula_text = std::move(formula);
    cell->tree = std::move(tree);
    requeue_formula_mentions_locked(row, col);
  }
}

void Sheet::set_cell_cached_value_locked(Cell& slot, Value v) {
  // The formula-result boundary has dropped any GROUPBY / PIVOTBY group's array and resolved INDEX's selection.
  assert(v.error_group_value() == nullptr && !v.array_selected() && "a group's array reached cell storage");
  v = contain_escape(v).without_error_handle();
  if (v.is_text()) {
    // Deep-copy the Text payload into a heap-stable `std::string` owned by
    // the Cell so the stored `cached_value` no longer references whatever
    // buffer the caller used (the recalc engine's per-evaluation `Arena`, or a
    // spill region's strings about to be replaced). Allocating a fresh `unique_ptr<std::string>` per
    // write keeps the bytes at a fixed heap address that survives the Cell
    // being relocated by a row's insert or growth — a bare `std::string`
    // would relocate its inline (SSO) bytes on every Cell move and dangle the
    // `string_view` we are about to store.
    //
    // Construct from `v.as_text()` directly: even when the caller passes the
    // cell's own current cached text back through this API, the new string
    // allocates its own buffer before we replace `cached_text_owned`, so the
    // source bytes remain valid for the duration of the construction.
    auto owned = std::make_unique<std::string>(v.as_text());
    const std::string_view view(*owned);
    slot.cached_text_owned = std::move(owned);
    slot.cached_value = Value::text(view);
  } else {
    slot.cached_value = v;
    slot.cached_text_owned.reset();
  }
}

void Sheet::set_cell_cached_value(std::uint32_t row, std::uint32_t col, Value v) {
  write_cached_value(row, col, std::move(v), false);
}

void Sheet::set_cell_calculated_value(std::uint32_t row, std::uint32_t col, Value v) {
  write_cached_value(row, col, std::move(v), true);
}

void Sheet::write_cached_value(std::uint32_t row, std::uint32_t col, Value v, bool calculated) {
  // Bounds checks are advisory: callers above this layer (parser, OOXML
  // reader, recalc engine) own coordinate validation. A debug assert
  // catches programming errors without imposing a release-mode branch.
  assert(row < kMaxRows && col < kMaxCols);

  // Cached-value updates do NOT trigger spill invalidation: the recalc
  // engine writes the post-evaluation result of a formula cell, and any
  // structural change (formula edit, literal write into a phantom) is
  // already routed through `set_cell_formula` / `set_cell_value` which
  // handle invalidation separately. Letting cached-value updates bypass
  // the spill table also keeps the spill anchor's `cached_value`
  // synchronised with `commit_spill` (which sets it to `cells[0]`).
  //
  // Locks `spill_mutex_` because it writes `rows_`, which the spill path
  // and concurrent observers also touch.
  const WriteLock guard(*this);
  const bool blank = v.is_blank();
  clear_rich_value_for_cached_locked(row, col, v);
  RowCells& row_cells = rows_[row];
  Cell& slot = row_cells.ensure(col);
  set_cell_cached_value_locked(slot, std::move(v));
  if (calculated) {
    slot.uncalculated_since_entry = false;
  }
  cell_enumeration_revision_.bump();
  if (blank) {
    demote_locked(row, col);
  } else {
    raise_used_row_locked(row);
  }
}

void Sheet::set_cell_cached_value_borrowed(std::uint32_t row, std::uint32_t col, Value v) {
  assert(row < kMaxRows && col < kMaxCols);

  // This is the reader-only counterpart to `set_cell_cached_value`: the
  // workbook-owned shared-string deque keeps Text payloads alive for the
  // workbook lifetime, so duplicating a shared value per cell would turn a
  // compact SST into O(number of cells) storage. Clear any evaluator-owned
  // backing allocation before installing the borrowed view.
  const WriteLock guard(*this);
  clear_rich_value_for_cached_locked(row, col, v);
  RowCells& row_cells = rows_[row];
  Cell& slot = row_cells.ensure(col);
  slot.cached_text_owned.reset();
  slot.cached_value = v.without_error_handle();
  cell_enumeration_revision_.bump();
  if (v.is_blank()) {
    demote_locked(row, col);
  } else {
    raise_used_row_locked(row);
  }
}

bool Sheet::load_literal_cell(std::uint32_t row, std::uint32_t col, Value v, std::optional<std::uint32_t> xf,
                              LoadedLiteral as, LoadRowReserve& reserve, bool* row_created) {
  assert(row < kMaxRows && col < kMaxCols && !v.is_blank());
  const WriteLock guard(*this);
  bool had_row = false;
  if (as == LoadedLiteral::kValue) {
    v = contain_escape(v);
    if (spill_table_ != nullptr) {
      // The spill step runs before the row lookup below because clearing a region can erase rows.
      const auto held = rows_.find(row);
      if (held != rows_.end() && held->second.find(col) != nullptr) {
        return false;
      }
      had_row = held != rows_.end();
      if (const std::optional<CellAddress> anchor = spill_displaced_by_write(spill_table_.get(), row, col)) {
        clear_spill_locked(anchor->row, anchor->col);
      }
    }
  }
  const auto [it, created] = rows_.try_emplace(row);
  RowCells& cells = it->second;
  if (!created && cells.find(col) != nullptr) {
    return false;
  }
  *row_created = as == LoadedLiteral::kValue && spill_table_ != nullptr ? !had_row : created;
  v = v.without_error_handle();
  if (as == LoadedLiteral::kValue) {
    clear_rich_value_locked(row, col);
  } else {
    clear_rich_value_for_cached_locked(row, col, v);
  }
  if (row != reserve.row) {
    reserve.previous = reserve.in_row != 0U ? reserve.in_row : reserve.previous;
    reserve.in_row = 0U;
    reserve.row = row;
  }
  if (cells.stored_count() == 0U) {
    cells.reserve(std::min<std::size_t>(reserve.previous, kMaxCols));
  }
  ++reserve.in_row;
  Cell& slot = cells.ensure(col);
  slot.cached_value = v;
  if (xf.has_value()) {
    slot.xf_index = *xf;
    slot.has_explicit_xf = true;
  }
  cell_enumeration_revision_.bump();
  raise_used_row_locked(row);
  return true;
}

void Sheet::set_cell_phonetic(std::uint32_t row, std::uint32_t col, std::string_view phonetic) {
  // Bounds checks are advisory: callers above this layer (OOXML reader)
  // own coordinate validation. A debug assert catches programming errors
  // without imposing a release-mode branch.
  assert(row < kMaxRows && col < kMaxCols);

  // Phonetic-annotation writes are not structural mutations of the cell
  // value — they parallel the surface text. Skip the spill-invalidation
  // dance that `set_cell_value` performs; the OOXML reader writes the
  // surface value first via `set_cell_cached_value`, and only the
  // post-hoc phonetic copy lands here.
  const WriteLock guard(*this);
  RowCells& row_cells = rows_[row];
  Cell& slot = row_cells.ensure(col);
  if (phonetic.empty()) {
    slot.set_phonetic_runs({});
  } else {
    // A caller supplying a bare kana string is annotating the whole cell:
    // there is no span vocabulary on this entry point, so the run covers
    // the surface text end to end. The span is computed now rather than
    // at write time because every value-mutating setter clears the
    // annotation, so the text it describes cannot change underneath it.
    const std::string_view surface = slot.cached_value.is_text() ? slot.cached_value.as_text() : std::string_view{};
    slot.set_phonetic_runs({PhoneticRun{0U, utf16_units_in(surface), std::string(phonetic)}});
  }
  cell_enumeration_revision_.bump();
  if (phonetic.empty()) {
    demote_locked(row, col);
  }
}

void Sheet::set_cell_phonetic_runs(std::uint32_t row, std::uint32_t col, std::vector<PhoneticRun> runs) {
  assert(row < kMaxRows && col < kMaxCols);

  const WriteLock guard(*this);
  const bool cleared = runs.empty();
  RowCells& row_cells = rows_[row];
  Cell& slot = row_cells.ensure(col);
  slot.set_phonetic_runs(std::move(runs));
  cell_enumeration_revision_.bump();
  if (cleared) {
    demote_locked(row, col);
  }
}

void Sheet::set_cell_format_runs(std::uint32_t row, std::uint32_t col, std::vector<TextRun> runs) {
  assert(row < kMaxRows && col < kMaxCols);

  const WriteLock guard(*this);
  const auto cells = rows_.find(row);
  Cell* slot = cells == rows_.end() ? nullptr : cells->second.find(col);
  if (slot == nullptr || !slot->cached_value.is_text() || !slot->formula_text.empty()) {
    return;
  }
  may_have_format_runs_ = may_have_format_runs_ || !runs.empty();
  slot->set_format_runs(std::move(runs));
  cell_enumeration_revision_.bump();
}

std::vector<const std::vector<TextRun>*> Sheet::cell_format_runs() const {
  std::vector<const std::vector<TextRun>*> out;
  if (!may_have_format_runs_) {
    return out;
  }
  const ReadLock guard(*this);
  std::vector<std::pair<std::uint64_t, const std::vector<TextRun>*>> found;
  for (const auto& [row, cells] : rows_) {
    for (const auto& [col, cell] : cells) {
      if (!cell.format_runs().empty()) {
        found.emplace_back((static_cast<std::uint64_t>(row) << 32U) | col, &cell.format_runs());
      }
    }
  }
  sort_by_index(found, [](const auto& lhs, const auto& rhs) { return lhs.first < rhs.first; });
  for (const auto& [at, runs] : found) {
    (void)at;
    out.push_back(runs);
  }
  return out;
}

void Sheet::edit_cell_run_fonts(const std::function<void(FontRecord&)>& edit) {
  if (!may_have_format_runs_) {
    return;
  }
  const WriteLock guard(*this);
  for (const auto& [row, cells] : rows_) {
    (void)row;
    for (const auto& [col, cell] : cells) {
      (void)col;
      if (cell.text_runs == nullptr) {
        continue;
      }
      for (TextRun& run : cell.text_runs->format) {
        if (run.font) {
          edit(*run.font);
        }
      }
    }
  }
}

void Sheet::set_cell_phonetic_props(std::uint32_t row, std::uint32_t col, PhoneticProperties props, bool explicit_pr) {
  assert(row < kMaxRows && col < kMaxCols);

  const WriteLock guard(*this);
  RowCells& row_cells = rows_[row];
  Cell& slot = row_cells.ensure(col);
  slot.phonetic_props = props;
  slot.phonetic_present = explicit_pr;
  cell_enumeration_revision_.bump();
  if (!explicit_pr) {
    demote_locked(row, col);
  }
}

void Sheet::set_cell_show_phonetic(std::uint32_t row, std::uint32_t col, bool show) {
  assert(row < kMaxRows && col < kMaxCols);

  const WriteLock guard(*this);
  RowCells& row_cells = rows_[row];
  row_cells.ensure(col).show_phonetic = show;
  cell_enumeration_revision_.bump();
  if (!show) {
    demote_locked(row, col);
  }
}

const Cell* Sheet::cell_at(std::uint32_t row, std::uint32_t col) const noexcept {
  const ReadLock guard(*this);
  return cell_at_locked(row, col);
}

const Cell* Sheet::cell_at_locked(std::uint32_t row, std::uint32_t col) const noexcept {
  const auto it = rows_.find(row);
  if (it == rows_.end()) {
    return nullptr;
  }
  return it->second.find(col);
}

void Sheet::erase_cell(std::uint32_t row, std::uint32_t col) {
  const WriteLock guard(*this);
  const auto it = rows_.find(row);
  if (it == rows_.end()) {
    return;
  }
  it->second.erase(col);
  clear_rich_value_locked(row, col);
  index_formula_cell_locked(row, col, false);
  cell_enumeration_revision_.bump();
}

bool Sheet::has_cell(std::uint32_t row, std::uint32_t col) const noexcept {
  return cell_at(row, col) != nullptr;
}

std::size_t Sheet::cell_count() const noexcept {
  const ReadLock guard(*this);
  std::size_t total = 0;
  for (const auto& kv : rows_) {
    total += kv.second.stored_count() + kv.second.run_count_in(0U, kMaxCols);
  }
  // Add dynamic-array spill phantoms that have no underlying stored slot. A
  // phantom that coincides with a stored cell is already counted above, so
  // only phantoms absent from `rows_` add to the total. This keeps the count
  // aligned with the flat enumeration exposed through the C ABI, which
  // surfaces phantoms via `resolve_cell_value`.
  //
  // Derived from each region's area rather than walked cell by cell: a spill
  // is one rectangle, and a whole-column one is 1,048,576 coordinates whose
  // individual hash lookups would run under this lock while every other
  // reader of the sheet waits.
  if (spill_table_ != nullptr) {
    for (const auto& kv : spill_table_->by_anchor) {
      const SpillRegion& region = kv.second;
      const std::uint64_t row_end = static_cast<std::uint64_t>(region.anchor_row) + region.rows;
      const std::uint64_t col_end = static_cast<std::uint64_t>(region.anchor_col) + region.cols;
      const std::size_t area = static_cast<std::size_t>(region.rows) * static_cast<std::size_t>(region.cols);
      const std::size_t materialised =
          materialised_cells_in_rect_locked(region.anchor_row, row_end, region.anchor_col, col_end);
      // Materialised slots inside the rectangle are already in `total`, so
      // only the remainder is new. `commit_spill` materialises the anchor, so
      // subtracting the materialised count also removes the anchor the
      // phantom set excludes; a region whose anchor slot is somehow absent
      // needs that exclusion applied by hand.
      total += area - materialised;
      if (!has_cell_or_style_locked(region.anchor_row, region.anchor_col)) {
        --total;
      }
    }
  }
  return total;
}

void Sheet::add_merge(MergeRange merge) {
  const WriteLock guard(*this);
  merges_.push_back(merge);
}

std::vector<MergeRange> Sheet::remove_merges_intersecting(MergeRange range) {
  const WriteLock guard(*this);
  keep_used_rows_locked();
  return extract_matching(merges_, [&range](const MergeRange& merge) { return intersects(merge, range); });
}

void Sheet::set_hyperlink(Hyperlink link) {
  const auto same = [&link](const Hyperlink& h) { return h.same_range(link); };
  const auto existing = std::find_if(hyperlinks_.begin(), hyperlinks_.end(), same);
  if (existing == hyperlinks_.end()) {
    hyperlinks_.push_back(std::move(link));
    return;
  }
  // A repeated range from a loaded file would otherwise survive the replacement.
  hyperlinks_.erase(std::remove_if(existing + 1, hyperlinks_.end(), same), hyperlinks_.end());
  *existing = std::move(link);
}

const Hyperlink* Sheet::hyperlink_at(std::uint32_t row, std::uint32_t col) const noexcept {
  for (const Hyperlink& link : hyperlinks_) {
    if (link.covers(row, col)) {
      return &link;
    }
  }
  return nullptr;
}

std::vector<Hyperlink> Sheet::remove_hyperlinks_intersecting(MergeRange range) {
  return extract_matching(hyperlinks_, [&range](const Hyperlink& link) {
    return link.intersects(range.first_row, range.first_col, range.last_row, range.last_col);
  });
}

bool Sheet::remove_merge_at(std::size_t index, MergeRange* removed) {
  const WriteLock guard(*this);
  if (index >= merges_.size()) {
    return false;
  }
  keep_used_rows_locked();
  if (removed != nullptr) {
    *removed = merges_[index];
  }
  merges_.erase(merges_.begin() + static_cast<std::ptrdiff_t>(index));
  return true;
}

std::size_t Sheet::clear_merges() {
  const WriteLock guard(*this);
  keep_used_rows_locked();
  const std::size_t removed = merges_.size();
  merges_.clear();
  return removed;
}

bool operator==(const OpaqueRichValueKey& a, const OpaqueRichValueKey& b) noexcept {
  return a.name == b.name && a.type == b.type && a.style == b.style && a.value == b.value &&
         a.rel_target == b.rel_target && a.rel_type == b.rel_type;
}

bool operator==(const OpaqueRichValue& a, const OpaqueRichValue& b) noexcept {
  return a.structure_type == b.structure_type && a.keys == b.keys && a.verbatim_vm == b.verbatim_vm;
}

namespace {

bool rich_value_key_less(const CellRichValue& entry, CellAddress key) noexcept {
  return entry.row != key.row ? entry.row < key.row : entry.col < key.col;
}

/// The lower bound of `(row, col)` in the key-ordered `values`, and whether the
/// entry there is that cell's.
template <class Values>
auto find_rich_value(Values& values, std::uint32_t row, std::uint32_t col) {
  const auto it = std::lower_bound(values.begin(), values.end(), CellAddress{row, col}, rich_value_key_less);
  return std::make_pair(it, it != values.end() && it->row == row && it->col == col);
}

}  // namespace

std::optional<OpaqueRichValue> Sheet::rich_value_at(std::uint32_t row, std::uint32_t col) const {
  if (rich_value_count_.get() == 0U) {
    return std::nullopt;
  }
  const ReadLock guard(*this);
  const auto [it, found] = find_rich_value(rich_values_, row, col);
  if (!found) {
    return std::nullopt;
  }
  return it->value;
}

void Sheet::set_rich_value(std::uint32_t row, std::uint32_t col, OpaqueRichValue value) {
  const WriteLock guard(*this);
  const auto [it, found] = find_rich_value(rich_values_, row, col);
  if (found) {
    it->value = std::move(value);
  } else {
    rich_values_.insert(it, CellRichValue{row, col, std::move(value)});
  }
  rich_value_count_.set(rich_values_.size());
}

void Sheet::clear_rich_value(std::uint32_t row, std::uint32_t col) {
  if (rich_value_count_.get() == 0U) {
    return;
  }
  const WriteLock guard(*this);
  clear_rich_value_locked(row, col);
}

void Sheet::clear_rich_value_locked(std::uint32_t row, std::uint32_t col) {
  if (rich_values_.empty()) {
    return;
  }
  const auto [it, found] = find_rich_value(rich_values_, row, col);
  if (found) {
    rich_values_.erase(it);
    rich_value_count_.set(rich_values_.size());
  }
}

void Sheet::clear_rich_value_for_cached_locked(std::uint32_t row, std::uint32_t col, const Value& v) {
  // A rich value's cell caches #VALUE!; any other result is no longer that value.
  if (!rich_values_.empty() && !(v.is_error() && v.as_error() == ErrorCode::Value)) {
    clear_rich_value_locked(row, col);
  }
}

std::vector<CellRichValue> Sheet::rich_values() const {
  if (rich_value_count_.get() == 0U) {
    return {};
  }
  const ReadLock guard(*this);
  return rich_values_;
}

Value Sheet::resolve_cell_value(std::uint32_t row, std::uint32_t col) const noexcept {
  const ReadLock guard(*this);
  if (const SpillRegion* covering = spill_region_covering_locked(row, col); covering != nullptr) {
    return covering->cells[SpillCellIndex(*covering, row, col)];
  }
  if (const Cell* c = cell_at_locked(row, col); c != nullptr) {
    return c->cached_value;
  }
  return Value::blank();
}

void Sheet::read_formula_cell(std::uint32_t row, std::uint32_t col, CellRead& out) const {
  out.exists_ = false;
  out.is_text_ = false;
  out.dynamic_array_ = false;
  out.formula_text_.clear();
  out.tree_root_ = nullptr;
  out.array_block_rows_ = 0U;
  out.array_block_cols_ = 0U;
  out.text_payload_.clear();
  out.value_ = Value::blank();
  if (!coord_in_grid(row, col)) {
    return;
  }

  // Everything below runs inside the one critical section, and nothing but
  // copies leaves it.
  const ReadLock guard(*this);
  const Cell* cell = cell_at_locked(row, col);
  out.exists_ = cell != nullptr;

  Value value = Value::blank();
  if (cell != nullptr && !cell->formula_text.empty()) {
    // Formula cell. A formula cell is never a spill phantom — it is either
    // an ordinary cell or a spill anchor, and `commit_spill` keeps an
    // anchor's `cached_value` equal to its region's first cell.
    out.formula_text_ = cell->formula_text;
    out.tree_root_ = cell->tree != nullptr ? &cell->tree->root() : nullptr;
    out.array_block_rows_ = cell->array_block_rows;
    out.array_block_cols_ = cell->array_block_cols;
    out.dynamic_array_ = cell->dynamic_array;
    value = cell->cached_value;
  } else if (const SpillRegion* covering = spill_region_covering_locked(row, col); covering != nullptr) {
    value = covering->cells[SpillCellIndex(*covering, row, col)];
  } else if (cell != nullptr) {
    value = cell->cached_value;
  }

  // A Text payload is a view into storage the writer owns; copy the bytes
  // so the reading thread stops depending on that allocation's lifetime.
  if (value.is_text()) {
    out.is_text_ = true;
    out.text_payload_ = value.as_text();
  } else {
    out.value_ = value;
  }
}

bool Sheet::read_spill_region_at_anchor(std::uint32_t row, std::uint32_t col, Arena& text_arena,
                                        std::vector<Value>& out_cells, std::uint32_t* out_rows,
                                        std::uint32_t* out_cols) const {
  const ReadLock guard(*this);
  if (spill_table_ == nullptr) {
    return false;
  }
  const auto it = spill_table_->by_anchor.find(CellAddress{row, col});
  if (it == spill_table_->by_anchor.end()) {
    return false;
  }
  const SpillRegion& region = it->second;
  out_cells.reserve(out_cells.size() + region.cells.size());
  for (const Value& value : region.cells) {
    out_cells.push_back(adopt_text_into(text_arena, value));
  }
  if (out_rows != nullptr) {
    *out_rows = region.rows;
  }
  if (out_cols != nullptr) {
    *out_cols = region.cols;
  }
  return true;
}

}  // namespace formulon
