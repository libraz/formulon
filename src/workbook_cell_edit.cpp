//
// Workbook cell writes: literal, text and formula setters, range erase and
// the dirty-marking around them, all under one hold of the engine mutex.

#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "io/dynamic_array_formula.h"
#include "io/future_functions.h"
#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "parser/external_book_spelling.h"
#include "parser/formula_prefix.h"
#include "parser/literal_spelling.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/text_ops.h"
#include "value.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"

namespace formulon {
namespace {
using detail::check_cell_target;
using detail::MayNameExternalBook;

// Refusal of a write into part of a legacy array formula
// block: a block is only ever replaced as a whole, so a write into one of
// its non-anchor cells leaves it unchanged. A write to the anchor replaces
// the whole block.
Expected<void, Error> check_not_part_of_array(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const std::optional<SpillFootprint> block = sheet.array_block_covering(row, col);
  if (block.has_value() && (block->anchor_row != row || block->anchor_col != col)) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "Cannot change part of an array",
                      "row=" + std::to_string(row) + " col=" + std::to_string(col));
  }
  return Expected<void, Error>::Ok();
}

// Refusal of a write into a What-If data table's result range:
// unlike an array, the whole table is only ever replaced or removed as one.
Expected<void, Error> check_not_part_of_data_table(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  if (sheet.data_table_covering(row, col) != nullptr) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "Cannot change part of a data table",
                      "row=" + std::to_string(row) + " col=" + std::to_string(col));
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

namespace detail {

// Target and block checks shared by the cell value, text, formula and picture setters.
Expected<void, Error> check_cell_writable(const std::vector<Sheet>& sheets, std::size_t sheet_index, std::uint32_t row,
                                          std::uint32_t col) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheets.size(), row, col));
  RETURN_IF_ERROR(check_not_part_of_array(sheets[sheet_index], row, col));
  return check_not_part_of_data_table(sheets[sheet_index], row, col);
}

// A failed dynamic-array commit keeps its attempted rectangle even though no
// phantom cells were materialised.  A mutation that vacates any one cell in
// that rectangle must wake the blocked producer so it can retry on the next
// recalc pass.  The Sheet query returns coordinate copies while holding its
// own lock; marking happens after that lock is released, preserving the
// workbook's engine-mutex -> sheet/spill-mutex order.
void mark_blocked_spill_anchors_intersecting(const eval::RecalcEngine::LockedMutator& mutator, std::size_t sheet_index,
                                             const std::vector<Sheet>& sheets, const SpillFootprint& rectangle) {
  for (const CellAddress anchor : sheets[sheet_index].blocked_spill_anchors_intersecting(
           rectangle.anchor_row, rectangle.anchor_col, rectangle.rows, rectangle.cols)) {
    mutator.mark_dirty(make_node(sheet_index, anchor.row, anchor.col));
  }
}

}  // namespace detail

namespace {
using detail::check_cell_writable;

// When `(row, col)` is a *phantom* of a committed spill region (i.e. a
// spill target that is not the anchor), a write here clears the region via
// `Sheet::set_cell_value` / `set_cell_formula`. The anchor is not a dep-graph
// dependent of the phantom, so nothing else dirties it; mark it dirty so the
// next recalc re-evaluates it — re-spilling if the write vacated the cell, or
// surfacing `#SPILL!` if it now blocks the footprint. Returns the region's
// rectangle for `block_displaced_spill`. Must be called BEFORE the sheet
// write, while the region still covers the cell. Precondition: caller holds
// the engine mutex for the lifetime of the `LockedMutator&`.
std::optional<SpillFootprint> mark_spill_anchor_dirty_if_covered(const eval::RecalcEngine::LockedMutator& mutator,
                                                                 std::size_t sheet_index,
                                                                 const std::vector<Sheet>& sheets, std::uint32_t row,
                                                                 std::uint32_t col) {
  const SpillRegion* covering = sheets[sheet_index].spill_region_covering(row, col);
  if (covering == nullptr) {
    return std::nullopt;
  }
  if (covering->anchor_row == row && covering->anchor_col == col) {
    return std::nullopt;  // Writing the anchor itself is already handled by the caller.
  }
  mutator.mark_dirty(make_node(sheet_index, covering->anchor_row, covering->anchor_col));
  return SpillFootprint{covering->anchor_row, covering->anchor_col, covering->rows, covering->cols};
}

// After the write: the anchor of the spill it displaced shows `#SPILL!` at
// once, without waiting for a calculation, when the written cell blocks it.
void block_displaced_spill(Sheet& sheet, const std::optional<SpillFootprint>& displaced) {
  if (!displaced.has_value()) {
    return;
  }
  const auto& [row, col, rows, cols] = *displaced;
  const Sheet::SpillProbe probe = sheet.probe_spill_footprint(row, col, rows, cols);
  if (probe.admission == Sheet::SpillAdmission::kBlocked) {
    sheet.reject_spill_footprint(row, col, rows, cols, probe.cause);
  }
}

void mark_blocked_spill_anchors_released_by_cell(const eval::RecalcEngine::LockedMutator& mutator,
                                                 std::size_t sheet_index, const std::vector<Sheet>& sheets,
                                                 std::uint32_t row, std::uint32_t col) {
  // A write into an existing spill clears the entire committed rectangle,
  // not just the addressed cell. Snapshot that rectangle before the write and
  // wake every pending producer intersecting it.
  if (const auto rectangle = sheets[sheet_index].committed_spill_footprint_covering(row, col); rectangle.has_value()) {
    detail::mark_blocked_spill_anchors_intersecting(mutator, sheet_index, sheets, *rectangle);
  }
  detail::mark_blocked_spill_anchors_intersecting(mutator, sheet_index, sheets, SpillFootprint{row, col, 1U, 1U});
}

// Dirties the cell, its dependents and every spill anchor the write wakes,
// drops the cell's outgoing edges and its error detail. Returns the spill the
// write displaces. Precondition: caller holds the engine mutex; call before
// the sheet write.
std::optional<SpillFootprint> prepare_cell_overwrite(const eval::RecalcEngine::LockedMutator& mutator,
                                                     std::size_t sheet_index, std::vector<Sheet>& sheets,
                                                     std::uint32_t row, std::uint32_t col) {
  const Cell* previous = sheets[sheet_index].cell_at(row, col);
  const bool removed_formula = previous != nullptr && !previous->formula_text.empty();
  sheets[sheet_index].clear_error_detail(row, col);
  const eval::CellNodeId node = make_node(sheet_index, row, col);
  mutator.mark_dirty(node);
  detail::mark_dependents_dirty(mutator, node);
  mark_blocked_spill_anchors_released_by_cell(mutator, sheet_index, sheets, row, col);
  mutator.clear_cell_dependencies(node, removed_formula, eval::FormulaText::kRemoved, sheets[sheet_index]);
  return mark_spill_anchor_dirty_if_covered(mutator, sheet_index, sheets, row, col);
}

}  // namespace

Expected<void, Error> Workbook::check_block_writable(std::size_t sheet_index, const MergeRange& block) const {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheets_.size(), block.last_row, block.last_col));
  const Sheet& sheet = sheets_[sheet_index];
  for (std::uint32_t row = block.first_row; row <= block.last_row; ++row) {
    for (std::uint32_t col = block.first_col; col <= block.last_col; ++col) {
      RETURN_IF_ERROR(check_not_part_of_data_table(sheet, row, col));
      const std::optional<SpillFootprint> array = sheet.array_block_covering(row, col);
      if (array.has_value() && !contains(block, array->anchor_row, array->anchor_col)) {
        RETURN_IF_ERROR(check_not_part_of_array(sheet, row, col));
      }
    }
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_cell_value(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                               Value value) {
  RETURN_IF_ERROR(check_cell_writable(sheets_, sheet_index, row, col));
  put_cell_value(sheet_index, row, col, value);
  return Expected<void, Error>::Ok();
}

void Workbook::put_cell_value(std::size_t sheet_index, std::uint32_t row, std::uint32_t col, Value value) {
  // The cell is becoming a literal: drop outgoing edges (the old formula's
  // reads), but preserve incoming edges so other formulas that *read* this
  // cell continue to re-evaluate when the literal changes.
  // `clear_cell_dependencies` does exactly that — `unregister_formula`
  // would also remove the incoming edges, which is wrong here.
  //
  // Mark dependents *before* clearing the cell's outgoing edges so the
  // reverse-edge snapshot still describes the pre-clear graph. (Clearing
  // outgoing edges does not actually drop incoming edges, but doing the
  // mark first keeps the ordering robust against future API changes.)
  //
  // The entire compound mutation — three engine operations plus the
  // `Sheet` write — is performed under a single hold of the engine
  // mutex so a concurrent `recalc_parallel` (which holds the same
  // mutex for the duration of its pass) cannot observe a half-applied
  // edit. Going through the public engine API would release and
  // re-acquire the lock between every step and let the `Sheet` write
  // race against the recalc worker reading the same cell.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  put_cell_value_locked(sheet_index, row, col, value);
}

void Workbook::put_cell_value_locked(std::size_t sheet_index, std::uint32_t row, std::uint32_t col, Value value) {
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  const std::optional<SpillFootprint> displaced = prepare_cell_overwrite(mutator, sheet_index, sheets_, row, col);
  sheets_[sheet_index].set_cell_value(row, col, value);
  block_displaced_spill(sheets_[sheet_index], displaced);
}

Expected<void, Error> Workbook::set_cell_text(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                              std::string_view text) {
  RETURN_IF_ERROR(check_cell_writable(sheets_, sheet_index, row, col));
  put_cell_text(sheet_index, row, col, text);
  return Expected<void, Error>::Ok();
}

void Workbook::put_cell_text(std::size_t sheet_index, std::uint32_t row, std::uint32_t col, std::string_view text) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  put_cell_text_locked(sheet_index, row, col, text);
}

void Workbook::put_cell_text_locked(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                    std::string_view text) {
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  const std::optional<SpillFootprint> displaced = prepare_cell_overwrite(mutator, sheet_index, sheets_, row, col);
  sheets_[sheet_index].set_cell_text(row, col, text);
  block_displaced_spill(sheets_[sheet_index], displaced);
}

void Workbook::erase_cells_in(std::size_t sheet_index, const MergeRange& rect) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  erase_cells_in_locked(sheet_index, rect);
}

void Workbook::erase_cells_in_locked(std::size_t sheet_index, const MergeRange& rect) {
  Sheet& sheet = sheets_[sheet_index];
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  const std::uint64_t col_end = static_cast<std::uint64_t>(rect.last_col) + 1U;
  std::vector<CellAddress> stored;
  std::vector<std::uint32_t> styled_rows;
  for (std::uint64_t row = rect.first_row; row <= rect.last_row; ++row) {
    const auto it = sheet.rows().find(static_cast<std::uint32_t>(row));
    if (it == sheet.rows().end()) {
      continue;
    }
    for (const RowCells::Entry entry : it->second.entries_in(rect.first_col, col_end)) {
      stored.push_back(CellAddress{static_cast<std::uint32_t>(row), entry.col});
    }
    if (it->second.run_count_in(rect.first_col, col_end) != 0U) {
      styled_rows.push_back(static_cast<std::uint32_t>(row));
    }
  }
  // Like a literal write, the erase re-evaluates whatever read the cell.
  for (const CellAddress address : stored) {
    prepare_cell_overwrite(mutator, sheet_index, sheets_, address.row, address.col);
    sheet.erase_cell(address.row, address.col);
  }
  // Formatted blanks carry no value, so nothing reads them.
  for (const std::uint32_t row : styled_rows) {
    sheet.clear_style_runs(row, rect.first_col, col_end);
  }
}

namespace {

/// `text` with an `@` inserted at each node `io::xlsb::legacy_intersections` names. `kept`, when given, is the
/// cell's kept tree of `text`, which is the same parse of the same body, so it stands in for parsing again.
std::string InsertLegacyIntersections(std::string text, const io::xlsb::NameShapes& name_shapes,
                                      const parser::AstNode* kept = nullptr) {
  const std::size_t body_at = formula_prefix_len(text);
  Arena arena;
  const parser::AstNode* root =
      kept != nullptr ? kept : parser::parse_strict(std::string_view(text).substr(body_at), arena);
  if (root == nullptr) {
    return text;
  }
  // Byte offsets into the body; a node's range counts UTF-16 units.
  const std::string_view body = std::string_view(text).substr(body_at);
  std::vector<std::uint32_t> at;
  for (const parser::AstNode* node : io::xlsb::legacy_intersections(*root, name_shapes)) {
    if (node->kind() != parser::NodeKind::ImplicitIntersection) {
      // A parenthesised operand takes the `@` inside its parentheses: `(@A1:A3)`.
      auto start = static_cast<std::uint32_t>(utf16_to_byte_offset(body, node->range().start));
      for (std::uint16_t pairs = node->paren_depth(); pairs > 0U && body_at + start < text.size(); ++start) {
        if (text[body_at + start] == '(') {
          --pairs;
        }
      }
      at.push_back(start);
    }
  }
  // Right to left, so each insertion leaves the earlier offsets valid.
  sort_ascending(at);
  for (auto it = at.rbegin(); it != at.rend(); ++it) {
    text.insert(body_at + *it, 1U, '@');
  }
  return text;
}

}  // namespace

void Workbook::apply_legacy_implicit_intersections() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const io::NameShapePass shape_pass(*this);
  for (std::size_t sheet_index = 0; sheet_index < sheets_.size(); ++sheet_index) {
    const io::xlsb::NameShapes name_shapes = shape_pass.for_sheet(sheet_index);
    Sheet& sheet = sheets_[sheet_index];
    for (const CellAddress address : sheet.all_formula_cells()) {
      const Cell* cell = sheet.cell_at(address.row, address.col);
      // A dynamic-array formula already says where it intersects, and a CSE
      // block evaluates as an array.
      if (cell == nullptr || cell->dynamic_array || cell->array_block_rows != 0U) {
        continue;
      }
      std::string text = InsertLegacyIntersections(cell->formula_text, name_shapes,
                                                   cell->tree != nullptr ? &cell->tree->root() : nullptr);
      if (text != cell->formula_text) {
        rewrite_cell_formula_text(sheet, address.row, address.col, std::move(text), kept_tree_bytes_);
      }
    }
  }
}

std::string Workbook::with_legacy_intersections(std::string text, std::size_t sheet_index) const {
  return InsertLegacyIntersections(std::move(text), io::name_shapes(*this, sheet_index));
}

std::string Workbook::normalize_formula_text(std::string formula, FormulaSource source, PrefixFilter strips_prefix) {
  std::string text = parser::spell_storage_operators(parser::strip_storage_prefixes(
      formula, strips_prefix != nullptr ? strips_prefix : &io::has_storage_prefix, &io::stored_call_is_builtin));
  if (source == FormulaSource::kEntered) {
    text = parser::spell_entered_formula(text);
  }
  return text;
}

Expected<void, Error> Workbook::set_cell_formula(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                                 std::string formula, FormulaSource source) {
  RETURN_IF_ERROR(check_cell_writable(sheets_, sheet_index, row, col));
  put_cell_formula(sheet_index, row, col, std::move(formula), source, 0U, 0U);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_cell_formula(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                                 PreparedFormula formula) {
  RETURN_IF_ERROR(check_cell_writable(sheets_, sheet_index, row, col));
  put_cell_formula(sheet_index, row, col, std::move(formula), 0U, 0U);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_loaded_cell_formula(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                                        std::string formula, FormulaSource source,
                                                        PrefixFilter strips_prefix) {
  RETURN_IF_ERROR(check_cell_writable(sheets_, sheet_index, row, col));
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  put_cell_formula_locked(sheet_index, row, col,
                          prepare_formula(std::move(formula), source, nullptr,
                                          strips_prefix != nullptr ? strips_prefix : &io::has_storage_prefix),
                          0U, 0U, DynamicArrayMark::kSetByReader);
  return Expected<void, Error>::Ok();
}

void Workbook::note_sheet_awaiting_dynamic_array_marks(std::size_t sheet_index) {
  if (sheet_index >= sheets_awaiting_dynamic_array_marks_.size()) {
    sheets_awaiting_dynamic_array_marks_.resize(sheet_index + 1U);
  }
  sheets_awaiting_dynamic_array_marks_[sheet_index] = true;
}

void Workbook::apply_loaded_dynamic_array_marks(std::size_t sheet_index,
                                                const std::unordered_set<std::uint64_t>& marked) {
  io::apply_loaded_dynamic_array_marks(sheets_[sheet_index], marked);
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
    for (const MergeRange& block : sheets_[sheet_index].array_blocks()) {
      mutator.note_array_block(make_node(sheet_index, block.first_row, block.first_col));
    }
  }
  if (sheet_index < sheets_awaiting_dynamic_array_marks_.size()) {
    sheets_awaiting_dynamic_array_marks_[sheet_index] = false;
  }
}

void Workbook::put_cell_formula(std::size_t sheet_index, std::uint32_t row, std::uint32_t col, std::string formula,
                                FormulaSource source, std::uint32_t block_rows, std::uint32_t block_cols) {
  // The compound mutation runs under a single hold of the engine mutex so a
  // concurrent `recalc_parallel` does not see a half-applied edit -- see the
  // comment in `put_cell_value` for the full rationale.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  put_cell_formula_locked(sheet_index, row, col, std::move(formula), source, block_rows, block_cols);
}

void Workbook::put_cell_formula(std::size_t sheet_index, std::uint32_t row, std::uint32_t col, PreparedFormula formula,
                                std::uint32_t block_rows, std::uint32_t block_cols) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  put_cell_formula_locked(sheet_index, row, col, std::move(formula), block_rows, block_cols);
}

Workbook::PrefixFilter Workbook::held_prefix_filter() const {
  return io::loaded_prefix_filter(excel_profile_.host);
}

std::string Workbook::prepare_cell_formula(std::string formula, FormulaSource source,
                                           PrefixFilter strips_prefix) const {
  if (strips_prefix == nullptr && source == FormulaSource::kRendered) {
    strips_prefix = held_prefix_filter();
  }
  // Every reader and binding funnels through here: storage prefixes become formula-bar spelling so `_xlpm.` names
  // resolve and the writer can re-apply them on save; explicit self-book names bind to workbook scope.
  formula = normalize_formula_text(std::move(formula), source, strips_prefix);
  if (source == FormulaSource::kEntered && !file_name().empty()) {
    formula = parser::bind_self_book_names(formula, file_name());
  }
  return formula;
}

PreparedFormula Workbook::prepare_formula(std::string formula, FormulaSource source, PreparedFormula* reuse,
                                          PrefixFilter strips_prefix) const {
  PreparedFormula prepared(prepare_cell_formula(std::move(formula), source, strips_prefix));
  const std::string_view body = strip_formula_prefix(prepared.text);
  if (reuse != nullptr && reuse->root != nullptr && strip_formula_prefix(reuse->text) == body) {
    prepared.arena = std::move(reuse->arena);
    prepared.root = reuse->root;
    reuse->root = nullptr;
  } else {
    prepared.root = parse_indexable_formula(body, prepared.arena);
  }
  return prepared;
}

EditClosure Workbook::formula_write_closure(std::size_t sheet, std::uint32_t first_row, std::uint32_t first_col,
                                            std::uint32_t last_row, std::uint32_t last_col,
                                            std::string_view formula) const {
  if (eval::detail::in_engine_reentry_scope() || sheet >= sheets_.size()) {
    return EditClosure::kCannot;
  }
  return formula_write_closure(sheet, first_row, first_col, last_row, last_col,
                               prepare_formula(std::string(formula), FormulaSource::kEntered));
}

EditClosure Workbook::formula_write_closure(std::size_t sheet, std::uint32_t first_row, std::uint32_t first_col,
                                            std::uint32_t last_row, std::uint32_t last_col,
                                            const PreparedFormula& formula) const {
  return formula_write_closure(sheet, first_row, first_col, first_row, first_col, last_row, last_col, formula);
}

EditClosure Workbook::formula_write_closure(std::size_t sheet, std::uint32_t anchor_row, std::uint32_t anchor_col,
                                            std::uint32_t first_row, std::uint32_t first_col, std::uint32_t last_row,
                                            std::uint32_t last_col, const PreparedFormula& formula) const {
  if (eval::detail::in_engine_reentry_scope() || sheet >= sheets_.size() || formula.root == nullptr) {
    return EditClosure::kCannot;
  }
  // External link bookkeeping leaves the AST and local dependencies unchanged.
  const eval::CellNodeId anchor = make_node(sheet, anchor_row, anchor_col);
  const auto deps = eval::extract_deps(*formula.root, anchor, *this);
  return engine_->write_closes_cycle(*this, anchor.sheet_id, first_row, first_col, last_row, last_col, deps)
             ? EditClosure::kMay
             : EditClosure::kCannot;
}

void Workbook::put_cell_formula_locked(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                       std::string formula, FormulaSource source, std::uint32_t block_rows,
                                       std::uint32_t block_cols) {
  put_cell_formula_locked(sheet_index, row, col, prepare_formula(std::move(formula), source), block_rows, block_cols);
}

void Workbook::put_cell_formula_locked(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                       PreparedFormula formula, std::uint32_t block_rows, std::uint32_t block_cols,
                                       DynamicArrayMark mark) {
  const eval::CellNodeId node = make_node(sheet_index, row, col);
  const parser::AstNode* root = formula.root;
  const std::string_view src = strip_formula_prefix(formula.text);
  const bool may_name_external_book = MayNameExternalBook(src) || src.find('!') != std::string_view::npos;

  {
    const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
    // Query the covering spill BEFORE the sheet write clears it, so a write
    // into a live spill's phantom re-dirties the anchor.
    const std::optional<SpillFootprint> displaced =
        mark_spill_anchor_dirty_if_covered(mutator, sheet_index, sheets_, row, col);
    mark_blocked_spill_anchors_released_by_cell(mutator, sheet_index, sheets_, row, col);
    sheets_[sheet_index].clear_error_detail(row, col);
    // The registration below wakes the readers of the new block; those of a replaced one are found before it goes.
    if (const Cell* previous = sheets_[sheet_index].cell_at(row, col);
        previous != nullptr && previous->array_block_rows != 0U) {
      mutator.mark_observers_dirty(node, sheets_[sheet_index]);
    }
    // Persist the formula text on the sheet first so a later `recalc()`
    // reads what the user actually typed. This also resets `cached_value`
    // to blank. The cell keeps the parse within the tree budget; a kept
    // arena moves with its nodes in place, so `root` stays valid below.
    sheets_[sheet_index].set_cell_formula(row, col, std::move(formula.text),
                                          keep_formula_tree(formula, kept_tree_bytes_));
    block_displaced_spill(sheets_[sheet_index], displaced);
    // Marked as Excel 365 marks a typed formula; a reader sets the file's own mark at the end of the sheet.
    const bool reader_marks = mark == DynamicArrayMark::kSetByReader;
    sheets_[sheet_index].set_cell_dynamic_array(row, col,
                                                !reader_marks && block_rows == 0U && root != nullptr &&
                                                    io::entered_as_dynamic_array(*this, sheet_index, *root));
    if (reader_marks) {
      note_sheet_awaiting_dynamic_array_marks(sheet_index);
    }
    sheets_[sheet_index].set_cell_array_block(row, col, block_rows, block_cols);
    // A file's formula arrives calculated, or marked otherwise by its reader; an edit enters it uncalculated.
    sheets_[sheet_index].set_cell_uncalculated_since_entry(row, col, !reader_marks);

    if (root != nullptr) {
      if (may_name_external_book) {
        bind_external_books_unlocked(*root);
      }
      mutator.register_formula(node, *root, *this);
      if (reader_marks && parser::calls_volatile_function(*root)) {
        if (sheet_index >= loaded_volatile_calls_.size()) {
          loaded_volatile_calls_.resize(sheet_index + 1U);
        }
        loaded_volatile_calls_[sheet_index].push_back(CellAddress{row, col});
      }
    } else {
      // Hard parse failure, or a valid prefix trailed by unparseable
      // tokens. Drop the cell's outgoing edges rather than register dependencies
      // for a recovered prefix that is not the whole formula; the cell stays,
      // so its readers keep their edges to it. It surfaces `#NAME?` at the
      // next recalc (via the strict gate in cell_evaluator).
      mutator.clear_cell_dependencies(node, /*registered_formula_removed=*/true, eval::FormulaText::kKept,
                                      sheets_[sheet_index]);
    }

    // Mark the cell dirty and propagate to direct dependents.
    mutator.mark_dirty(node);
    detail::mark_dependents_dirty(mutator, node);
  }
}

void Workbook::mark_cell_dependents_dirty(std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  if (sheet_index >= sheets_.size() || !Sheet::coord_in_grid(row, col)) {
    return;
  }
  const eval::CellNodeId node = make_node(sheet_index, row, col);
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  detail::mark_dependents_dirty(mutator, node);
}

}  // namespace formulon
