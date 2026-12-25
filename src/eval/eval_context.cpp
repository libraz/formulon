//
// Implementation of `EvalContext::resolve_ref`. The contract — in particular
// the full mapping from `Reference` shape to returned `Value` — lives in the
// header Doxygen; this file only executes it.

#include "eval/eval_context.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <vector>

#include "eval/builtin_names.h"
#include "eval/cell_evaluator.h"
#include "eval/declared_rect.h"
#include "eval/error_origin.h"
#include "eval/eval_state.h"
#include "eval/formula_abandon.h"
#include "eval/function_registry.h"
#include "eval/implicit_intersection.h"
#include "eval/range_args.h"
#include "eval/spill_committer.h"
#include "eval/tree_walker.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

EvalContext::EvalContext(const Workbook& workbook, const Sheet& current_sheet, EvalState& state) noexcept
    : current_sheet_(&current_sheet),
      state_(&state),
      workbook_(&workbook),
      excel_profile_(workbook.excel_profile()),
      text_index_unit_(workbook.text_index_unit()) {}

EvalContext EvalContext::workbook_only(const Workbook& workbook, const Sheet& current_sheet) noexcept {
  EvalContext out;
  out.current_sheet_ = &current_sheet;
  out.workbook_ = &workbook;
  out.excel_profile_ = workbook.excel_profile();
  out.text_index_unit_ = workbook.text_index_unit();
  return out;
}

namespace {

// The sheet of `workbook` a reference qualifier `sheet_name` reaches: a
// chartsheet holds no cells a reference can read, so it reaches none.
const Sheet* referenced_sheet(const Workbook& workbook, std::string_view sheet_name) {
  const Sheet* target = workbook.sheet_by_name(sheet_name);
  return target != nullptr && target->kind() != SheetKind::kChartsheet ? target : nullptr;
}

// Resolves the target sheet for a reference given a (possibly empty) sheet
// name, the bound current sheet, and the bound workbook.
//
// On success, returns a non-null `Sheet*`. On failure — the ref is
// qualified but no workbook is bound, or the named sheet is not present —
// returns `nullptr` and writes the error code (`Ref`) into `*out_err`.
//
// Assumes `current_sheet` is non-null when `sheet_name` is empty; callers
// must short-circuit the unbound-context case before invoking this helper.
const Sheet* resolve_target_sheet(std::string_view sheet_name, const Sheet* current_sheet, const Workbook* workbook,
                                  ErrorCode* out_err) {
  if (sheet_name.empty()) {
    return current_sheet;
  }
  if (workbook == nullptr) {
    *out_err = ErrorCode::Ref;
    return nullptr;
  }
  const Sheet* target = referenced_sheet(*workbook, sheet_name);
  if (target == nullptr) {
    *out_err = ErrorCode::Ref;
    return nullptr;
  }
  return target;
}

// Writes the computed shape into the optional out-params, tolerating null.
void set_shape(std::uint32_t* out_rows, std::uint32_t* out_cols, std::uint32_t rows, std::uint32_t cols) {
  if (out_rows != nullptr) {
    *out_rows = rows;
  }
  if (out_cols != nullptr) {
    *out_cols = cols;
  }
}

// Common short-circuit checks shared by both overloads: unbound context,
// cross-sheet lookup, full-column / full-row, out-of-bounds. On success the
// resolved owning sheet is returned (equal to `current_sheet` for
// unqualified refs, or the workbook-looked-up sheet for qualified ones); on
// any short circuit the function returns `nullptr` and writes the Excel
// error sentinel the caller must return into `*out_value`.
const Sheet* resolve_ref_target(const Sheet* current_sheet, const Workbook* workbook, const parser::Reference& ref,
                                Value* out_value) {
  if (current_sheet == nullptr) {
    *out_value = Value::error(ErrorCode::Name);
    return nullptr;
  }
  // Cross-sheet resolution: without a workbook or a known target sheet,
  // `#REF!`. With a match, the target becomes the current sheet for the
  // remainder of the preamble.
  ErrorCode sheet_err = ErrorCode::Ref;
  const Sheet* target = resolve_target_sheet(ref.sheet, current_sheet, workbook, &sheet_err);
  if (target == nullptr) {
    *out_value = Value::error(sheet_err);
    return nullptr;
  }
  if (ref.is_full_col || ref.is_full_row) {
    // Whole-column / whole-row references are ranges; in scalar context they
    // degrade to #VALUE! until array evaluation lands.
    *out_value = Value::error(ErrorCode::Value);
    return nullptr;
  }
  if (!Sheet::coord_in_grid(ref.row, ref.col)) {
    *out_value = Value::error(ErrorCode::Ref);
    return nullptr;
  }
  return target;
}

bool is_received_kind(ErrorCode code) noexcept {
  return code == ErrorCode::Value || code == ErrorCode::Name || code == ErrorCode::NA;
}

// `value`, a `#VALUE!`, `#NAME?` or `#N/A` read from a cell that caches it with a rich detail, arrives as received.
Value received_error(const Value& value) {
  const ErrorCode code = value.as_error();
  note_received_error(code);
  return Value::error(code, mint_error_handle(CellErrorDetail{code, CellErrorDetail::Shape::kPropagated, 0U, 0U}));
}

// The value of error cell `(row, col)` as read: received when it, or the spilled element there, caches a rich
// `#VALUE!`, `#NAME?` or `#N/A`.
Value read_error_cell(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Value& value) {
  const ErrorCode code = value.as_error();
  if (!is_received_kind(code)) {
    return value;
  }
  std::optional<CellErrorDetail> detail;
  if (sheet.spill_element_detail_count() != 0U) {
    detail = sheet.spill_element_detail_at(row, col);
  }
  if (!detail.has_value()) {
    detail = sheet.error_detail_at(row, col);
  }
  return detail.has_value() && detail->code == code ? received_error(value) : value;
}

// Gives each rich `#VALUE!` / `#NAME?` / `#N/A` of `cells`, the row-major values of the inclusive rectangle, a received
// handle; the rectangle's first error, when rich, is noted as received. `skip` holds a replacement value.
void receive_rich_errors(const Sheet& sheet, std::uint32_t r_min, std::uint32_t c_min, std::uint32_t r_max,
                         std::uint32_t c_max, Value* cells, std::optional<std::size_t> skip) {
  std::vector<std::pair<CellAddress, CellErrorDetail>> details;
  sheet.error_details_in(r_min, c_min, r_max, c_max, &details);
  if (details.empty()) {
    return;
  }
  const std::size_t width = static_cast<std::size_t>(c_max - c_min) + 1U;
  const std::size_t total = (static_cast<std::size_t>(r_max - r_min) + 1U) * width;
  const Value* first = std::find_if(cells, cells + total, [](const Value& v) { return v.is_error(); });
  const auto first_index = static_cast<std::size_t>(first - cells);
  for (const auto& [address, detail] : details) {
    const std::size_t index =
        static_cast<std::size_t>(address.row - r_min) * width + static_cast<std::size_t>(address.col - c_min);
    Value& cell = cells[index];
    if (index == skip || !cell.is_error() || cell.as_error() != detail.code || !is_received_kind(detail.code)) {
      continue;
    }
    if (cell.error_handle() == 0U) {
      cell = Value::error(detail.code,
                          mint_error_handle(CellErrorDetail{detail.code, CellErrorDetail::Shape::kPropagated, 0U, 0U}));
    }
    if (index == first_index) {
      note_received_error(detail.code);
    }
  }
}

}  // namespace

std::optional<std::uint32_t> EvalContext::current_sheet_index() const noexcept {
  if (sheet_index_memo_ == kSheetIndexUnresolved) {
    sheet_index_memo_ = kSheetIndexAbsent;
    for (std::size_t i = 0; workbook_ != nullptr && current_sheet_ != nullptr && i < workbook_->sheet_count(); ++i) {
      if (&workbook_->sheet(i) == current_sheet_) {
        sheet_index_memo_ = static_cast<std::uint32_t>(i);
        break;
      }
    }
  }
  if (sheet_index_memo_ == kSheetIndexAbsent) {
    return std::nullopt;
  }
  return sheet_index_memo_;
}

const Sheet* EvalContext::sheet_for_qualifier(std::string_view sheet_name) const noexcept {
  if (sheet_name.empty()) {
    return current_sheet_;
  }
  if (workbook_ == nullptr) {
    return nullptr;
  }
  return referenced_sheet(*workbook_, sheet_name);
}

std::optional<Sheet::PopulatedExtent> EvalContext::populated_extent(const Sheet& sheet, std::uint32_t first_row,
                                                                    std::uint32_t first_col, std::uint32_t last_row,
                                                                    std::uint32_t last_col) const noexcept {
  const auto merge = [](std::optional<Sheet::PopulatedExtent>* total,
                        const std::optional<Sheet::PopulatedExtent>& part) noexcept {
    if (!part.has_value()) {
      return;
    }
    if (!total->has_value()) {
      *total = part;
      return;
    }
    Sheet::PopulatedExtent& extent = total->value();
    extent.first_row = std::min(extent.first_row, part->first_row);
    extent.first_col = std::min(extent.first_col, part->first_col);
    extent.last_row = std::max(extent.last_row, part->last_row);
    extent.last_col = std::max(extent.last_col, part->last_col);
  };

  if (!Sheet::rect_in_grid(first_row, first_col, last_row, last_col)) {
    return std::nullopt;
  }
  const CellValueOverlay* overlay = cell_value_overlay_;
  const bool in_rect = overlay != nullptr && overlay->within(sheet, first_row, first_col, last_row, last_col);
  if (!in_rect || !overlay->value->is_blank()) {
    std::optional<Sheet::PopulatedExtent> extent = sheet.populated_extent(first_row, first_col, last_row, last_col);
    if (in_rect) {
      merge(&extent, Sheet::PopulatedExtent{overlay->row, overlay->col, overlay->row, overlay->col});
    }
    return extent;
  }

  // A blank proposal hides the stored cell: query the rest of the rectangle as four disjoint pieces.
  std::optional<Sheet::PopulatedExtent> extent;
  if (overlay->row > first_row) {
    merge(&extent, sheet.populated_extent(first_row, first_col, overlay->row - 1U, last_col));
  }
  if (overlay->row < last_row) {
    merge(&extent, sheet.populated_extent(overlay->row + 1U, first_col, last_row, last_col));
  }
  if (overlay->col > first_col) {
    merge(&extent, sheet.populated_extent(overlay->row, first_col, overlay->row, overlay->col - 1U));
  }
  if (overlay->col < last_col) {
    merge(&extent, sheet.populated_extent(overlay->row, overlay->col + 1U, overlay->row, last_col));
  }
  return extent;
}

Value EvalContext::resolve_ref(const parser::Reference& ref) const {
  Value short_circuit = Value::blank();
  const Sheet* target = resolve_ref_target(current_sheet_, workbook_, ref, &short_circuit);
  if (target == nullptr) {
    return short_circuit;
  }
  if (cell_value_overlay_ != nullptr) {
    if (const Value* replacement = cell_value_overlay_->lookup(*target, ref.row, ref.col); replacement != nullptr) {
      return *replacement;
    }
  }
  // Non-recursive path: a formula cell yields whatever is currently cached
  // (typically blank), which is exactly what the spill-aware read returns
  // for it — a formula cell is either an ordinary cell or a spill anchor,
  // and an anchor's `cached_value` tracks its region's first cell. Reading
  // through the sheet keeps the whole lookup inside one lock acquisition
  // and hands no `Cell*` back to this layer.
  note_value_reads(*target, ref.row, ref.col, ref.row, ref.col);
  return target->resolve_cell_value(ref.row, ref.col);
}

void EvalContext::note_value_reads(const Sheet& sheet, std::uint32_t first_row, std::uint32_t first_col,
                                   std::uint32_t last_row, std::uint32_t last_col) const {
  if (state_ != nullptr && state_->observing_reads()) {
    state_->note_reads(&sheet, first_row, first_col, last_row, last_col, marks_reads_);
  }
}

bool EvalContext::read_spill_region(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Arena& arena,
                                    const FunctionRegistry& registry, std::vector<Value>& out_cells,
                                    std::uint32_t* out_rows, std::uint32_t* out_cols) const {
  note_value_reads(sheet, row, col, row, col);
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  const std::size_t first_cell = out_cells.size();
  if (!sheet.read_spill_region_at_anchor(row, col, arena, out_cells, &rows, &cols)) {
    // A formula that does not spill is its own one-cell region, and so is a blocked spill's anchor, which holds
    // #SPILL!; a constant is none.
    const bool overlaid = cell_value_overlay_ != nullptr && cell_value_overlay_->lookup(sheet, row, col) != nullptr;
    if (!overlaid && sheet.blocked_spill_footprint_at(row, col).has_value()) {
      out_cells.push_back(Value::error(ErrorCode::Spill));
      set_shape(out_rows, out_cols, 1U, 1U);
      return true;
    }
    Sheet::CellRead read;
    sheet.read_formula_cell(row, col, read);
    if (overlaid || !read.is_formula() || read.value().is_array()) {
      return false;
    }
    parser::Reference anchor;
    anchor.row = row;
    anchor.col = col;
    const Value value = resolve_cell(sheet, anchor, arena, registry);
    if (value.is_array()) {
      return false;
    }
    out_cells.push_back(value);
    set_shape(out_rows, out_cols, 1U, 1U);
    return true;
  }
  // A proposal at the anchor replaces the spilling formula and a non-blank one at a phantom blocks the spill.
  const CellValueOverlay* overlay = cell_value_overlay_;
  if (overlay != nullptr && overlay->value != nullptr && overlay->sheet == &sheet && overlay->row >= row &&
      overlay->col >= col && overlay->row - row < rows && overlay->col - col < cols &&
      ((overlay->row == row && overlay->col == col) || !overlay->value->is_blank())) {
    out_cells.erase(out_cells.begin() + static_cast<std::ptrdiff_t>(first_cell), out_cells.end());
    return false;
  }
  if (sheet.has_error_details()) {
    receive_rich_errors(sheet, row, col, row + rows - 1U, col + cols - 1U, out_cells.data() + first_cell, std::nullopt);
  }
  set_shape(out_rows, out_cols, rows, cols);
  return true;
}

EvalContext EvalContext::without_read_observer() const noexcept {
  EvalContext copy = *this;
  if (state_ != nullptr && state_->observing_reads()) {
    copy.state_ = nullptr;
  }
  return copy;
}

Value EvalContext::resolve_ref(const parser::Reference& ref, Arena& arena, const FunctionRegistry& registry) const {
  Value short_circuit = Value::blank();
  const Sheet* target = resolve_ref_target(current_sheet_, workbook_, ref, &short_circuit);
  if (target == nullptr) {
    return short_circuit;
  }
  return resolve_cell(*target, ref, arena, registry);
}

Value EvalContext::resolve_cell(const Sheet& sheet, const parser::Reference& ref, Arena& arena,
                                const FunctionRegistry& registry) const {
  const Sheet* const target = &sheet;
  if (cell_value_overlay_ != nullptr) {
    if (const Value* replacement = cell_value_overlay_->lookup(*target, ref.row, ref.col); replacement != nullptr) {
      return adopt_text_into(arena, *replacement);
    }
  }
  note_value_reads(*target, ref.row, ref.col, ref.row, ref.col);

  // One lock acquisition covers "is this a formula cell" and both fields a
  // formula cell is read for. Holding a `Cell*` past the lock instead would
  // let a concurrent `set_cell_cached_value` rewrite `formula_text` and
  // `cached_value` — and free the Text buffer `cached_value` points at —
  // underneath the reads below.
  Sheet::CellRead read;
  target->read_formula_cell(ref.row, ref.col, read);
  if (!read.is_formula()) {
    // Phantom-aware read: an absent or literal cell resolves through the
    // spill table so phantom cells of a committed region are visible to
    // cross-cell references.
    const Value literal = adopt_text_into(arena, read.value());
    return literal.is_error() ? read_error_cell(*target, ref.row, ref.col, literal) : literal;
  }

  // Same-sheet mutable references are dispatched through SpillCommitter and
  // therefore already return the anchor scalar. A read-only context must
  // scalarize an ordinary formula reference itself. A cross-sheet reference
  // from a mutable context remains an uncommitted Array for the outer formula
  // owner; this preserves the existing no-cross-sheet-spill contract.
  const bool mutable_target = mutable_sheet_ != nullptr && target == mutable_sheet_;
  const bool scalarize_result = mutable_sheet_ == nullptr || mutable_target;
  const auto finish = [scalarize_result](const Value& v) { return scalarize_result ? implicit_intersect_value(v) : v; };

  // Formula cell. If no recursive state is bound, fall back to the
  // non-recursive behaviour so the two overloads agree.
  if (state_ == nullptr || state_->observing_reads()) {
    const Value cached = adopt_text_into(arena, read.value());
    return finish(cached.is_error() ? read_error_cell(*target, ref.row, ref.col, cached) : cached);
  }

  if (const Value* memo = state_->lookup_memo(target, ref.row, ref.col); memo != nullptr) {
    // The memo holds no handle; a rich error is received again as the cell stores it.
    return finish(memo->is_error() ? read_error_cell(*target, ref.row, ref.col, *memo) : *memo);
  }

  if (!state_->push_cell(target, ref.row, ref.col)) {
    // Direct or indirect cycle (possibly spanning sheets). With Excel's
    // "Enable iterative calculation" option on, a back-edge inside a cycle
    // resolves to the cell's last computed value (the iterative-calc driver
    // in `evaluate()` re-runs the anchor formula until it reaches a fixed
    // point, seeding each pass from the prior value). With iterative calc
    // off, `#REF!` is the closest Excel-observable error — Excel itself
    // shows 0 plus a circular-reference warning banner, which Formulon has
    // no surface for yet.
    if (workbook_ != nullptr && workbook_->iterative_options().runs_passes()) {
      if (state_->holds_cycle_members()) {
        state_->mark_cycle_through(target, ref.row, ref.col);
      }
      const Value cached = adopt_text_into(arena, read.value());
      return finish(cached);
    }
    // A cell reading itself is the only member of its cycle, and Excel
    // leaves such a cell at 0 unevaluated.
    if (state_->is_top_cell(target, ref.row, ref.col)) {
      abandon_formula();
    }
    return Value::error(ErrorCode::Ref);
  }

  // Parse `formula_text` in the caller's evaluation arena. Reusing a single
  // arena keeps text payloads readable after the recursive call returns.
  // `Cell::formula_text` is stored verbatim by `Sheet::set_cell_formula`,
  // so it may carry the leading `=` from external readers or hand-written
  // callers. Strip it through the shared helper so this resolver agrees
  // bit-for-bit with `recalc_engine.cpp` / `scheduler.cpp`.
  //
  // The source is interned first: the AST keeps views into it, a string
  // literal in the formula surfaces in `result` as a view into the same
  // bytes, and both outlive the snapshot the text was copied out of.
  const std::string_view source = arena.intern(strip_formula_prefix(read.formula_text()));
  parser::AstNode* root = parse_formula_entry(source, arena);

  Value result = Value::blank();
  if (root == nullptr) {
    // Hard parse failure, or a valid prefix trailed by unparseable tokens.
    // We refuse to resolve a recovered prefix as the referenced cell's
    // value; #NAME? matches the recursive-resolver failure contract.
    result = Value::error(ErrorCode::Name);
  } else {
    const EvalContext child_ctx =
        referenced_formula_context(*target, ref.row, ref.col, !read.dynamic_array() && read.array_block_rows() == 0U);
    result = stamp_picture_origins(evaluate(*root, arena, registry, child_ctx), arena);

    // Route every mutable recursive result through SpillCommitter. Arrays are
    // committed as usual; scalar/error results clear any previously committed
    // or blocked state at the referenced formula anchor. Cross-sheet results
    // remain read-only because spill commits across sheets are out of scope.
    if (mutable_target) {
      result = child_ctx.dispatch_array_result(result);
    }
    // A read-only recursive context cannot commit a dynamic-array result,
    // so an ordinary cell reference still exposes one scalar coordinate.
    result = finish(result);
  }

  // A cycle member keeps its stored value; its re-evaluation was one iteration ahead.
  if (state_->top_in_cycle()) {
    result = finish(adopt_text_into(arena, read.value()));
  }
  state_->pop_cell(target, ref.row, ref.col);
  state_->memoize(target, ref.row, ref.col, result);
  return result;
}

EvalContext EvalContext::referenced_formula_context(const Sheet& sheet, std::uint32_t row, std::uint32_t col,
                                                    bool legacy_formula_cell) const noexcept {
  // Crosses: what the run owns (workbook settings, recursion state, depth budgets, overlay, hooks, spill authority).
  // From the referenced cell: its sheet, anchor and legacy mark, as recalculation gives a cell. Nothing lexical to the
  // reading formula crosses (names, name-expansion chain, name scope, intersection mode); new fields stay behind.
  EvalContext child;
  child.workbook_ = workbook_;
  child.state_ = state_;
  child.excel_profile_ = excel_profile_;
  child.text_index_unit_ = text_index_unit_;
  child.date1904_ = date1904_;
  child.pinned_now_ = pinned_now_;
  child.mutable_sheet_ = mutable_sheet_;
  child.spill_release_callback_ = spill_release_callback_;
  child.spill_release_user_data_ = spill_release_user_data_;
  child.dynamic_read_callback_ = dynamic_read_callback_;
  child.dynamic_read_user_data_ = dynamic_read_user_data_;
  child.cell_value_overlay_ = cell_value_overlay_;
  child.eval_depth_counter_ = eval_depth_counter_;
  child.lambda_depth_counter_ = lambda_depth_counter_;
  child.current_sheet_ = &sheet;
  child.formula_row_ = row;
  child.formula_col_ = col;
  child.stored_formula_cell_ = true;
  child.legacy_formula_cell_ = legacy_formula_cell;
  return child;
}

Value EvalContext::dispatch_array_result(Value v) const {
  // Compatibility wrapper: the actual spill logic now lives on
  // `SpillCommitter` so non-`EvalContext` callers (and future call sites
  // that only need write authority) can opt in without inflating a full
  // evaluation context. An unbound `mutable_sheet_` or a missing formula-
  // cell anchor produces an inactive committer, which passes the array
  // through unchanged — preserving the historical behaviour exactly.
  Sheet* anchor_sheet = (mutable_sheet_ != nullptr && has_formula_cell()) ? mutable_sheet_ : nullptr;
  return SpillCommitter(anchor_sheet, formula_row_, formula_col_, spill_release_callback_, spill_release_user_data_)
      .commit(std::move(v));
}

namespace {

// The rectangle range expansion walks for `[lhs : rhs]`, together with the
// sheet it walks and that sheet's qualifier as the expansion resolves it.
struct WalkedRange {
  const Sheet* sheet = nullptr;
  std::string_view sheet_name;
  // Empty for a whole-axis reference with nothing to walk.
  std::optional<DeclaredRect> rect;
};

// `shared_extent(context)` yields the call's shared extent; it is consulted
// only for a whole-axis reference.
Expected<WalkedRange, ErrorCode> walk_range(const parser::Reference& lhs, const parser::Reference& rhs,
                                            const Sheet* current_sheet, const Workbook* workbook,
                                            WholeAxisExtent (*shared_extent)(const void*), const void* context,
                                            const CellValueOverlay* overlay) {
  if (current_sheet == nullptr) {
    return ErrorCode::Name;
  }

  ASSIGN_OR_RETURN(auto effective_sheet, merge_sheet_qualifiers(lhs.sheet, rhs.sheet, workbook, current_sheet));
  WalkedRange walked;
  walked.sheet_name = effective_sheet;

  ErrorCode sheet_err = ErrorCode::Ref;
  walked.sheet = resolve_target_sheet(walked.sheet_name, current_sheet, workbook, &sheet_err);
  if (walked.sheet == nullptr) {
    return sheet_err;
  }

  // The rectangle the endpoints declare, derived where every other consumer
  // of a static reference derives it. Endpoint ordering is normalised there,
  // so A3:A1 describes the same rectangle as A1:A3.
  ASSIGN_OR_RETURN(const auto declared, declared_rect(lhs, rhs));
  DeclaredRect rect = declared;
  if (!rect.whole_axis) {
    walked.rect = rect;
    return walked;
  }
  // Enumeration-only narrowing. A whole-column (`A:A` / `A:C`) or
  // whole-row (`1:1` / `1:3`) reference declares a whole grid axis; the
  // values worth walking end at the target sheet's populated extent, so
  // the unbounded axis is clamped to it and the expansion never physically
  // touches all `kMaxRows` / `kMaxCols` cells. `SUM(A:A)` on an empty
  // sheet is 0 without any per-row work.
  //
  // The bounded axis keeps its natural origin (row 0 for a column, column
  // 0 for a row) so positional consumers (INDEX / VLOOKUP column offsets)
  // see the reference's true top-left.
  //
  // The clamp is invisible to a consumer of the values — the cells it
  // drops are empty — and must stay invisible to everything else. It is
  // not the reference's shape, and `declared_range_rect` exists so that no
  // caller needing a shape has to reach for it. Where one call reads several
  // whole-axis references, `shared` walks them all to one length so they
  // stay the same shape as each other.
  const WholeAxisExtent shared = shared_extent(context);
  const bool column_span = rect.rows() == Sheet::kMaxRows;
  const std::uint32_t axis_len = column_span ? Sheet::kMaxRows : Sheet::kMaxCols;
  const std::uint32_t shared_len = std::min(column_span ? shared.rows : shared.cols, axis_len);
  const Sheet* band_sheet = column_span ? shared.rows_sheet : shared.cols_sheet;
  const std::uint32_t band_first = column_span ? shared.rows_band_first : shared.cols_band_first;
  const std::uint32_t band_last = column_span ? shared.rows_band_last : shared.cols_band_last;
  const std::uint32_t span_first = column_span ? rect.col_first : rect.row_first;
  const std::uint32_t span_last = column_span ? rect.col_last : rect.row_last;
  const bool covered =
      shared_len == axis_len || (band_sheet == walked.sheet && span_first >= band_first && span_last <= band_last);
  std::uint32_t walk_len = shared_len;
  if (!covered) {
    const std::optional<Sheet::PopulatedExtent> extent =
        walked.sheet->populated_extent(rect.row_first, rect.col_first, rect.row_last, rect.col_last);
    if (extent.has_value()) {
      walk_len = std::max(walk_len, (column_span ? extent->last_row : extent->last_col) + 1U);
    }
  }
  // A whole-axis walk reaches the overlay coordinate, blank proposals included, as positional consumers expect.
  if (overlay != nullptr && overlay->value != nullptr && overlay->sheet == walked.sheet &&
      Sheet::coord_in_grid(overlay->row, overlay->col)) {
    const bool overlay_in_band = column_span ? (overlay->col >= rect.col_first && overlay->col <= rect.col_last)
                                             : (overlay->row >= rect.row_first && overlay->row <= rect.row_last);
    if (overlay_in_band) {
      const std::uint32_t overlay_axis = column_span ? overlay->row : overlay->col;
      walk_len = std::max(walk_len, overlay_axis + 1U);
    }
  }
  if (walk_len == 0U) {
    return walked;
  }
  (column_span ? rect.row_last : rect.col_last) = walk_len - 1U;
  walked.rect = rect;
  return walked;
}

}  // namespace

Expected<std::vector<Value>, ErrorCode> EvalContext::expand_range(const parser::Reference& lhs,
                                                                  const parser::Reference& rhs, Arena& arena,
                                                                  const FunctionRegistry& registry,
                                                                  std::uint32_t* out_rows,
                                                                  std::uint32_t* out_cols) const {
  const Sheet* target_sheet = nullptr;
  ASSIGN_OR_RETURN(auto walked, walked_range_rect(lhs, rhs, &target_sheet));
  if (!walked.has_value()) {
    set_shape(out_rows, out_cols, 0, 0);
    return std::vector<Value>{};
  }
  const std::uint32_t r_min = walked->row_first;
  const std::uint32_t r_max = walked->row_last;
  const std::uint32_t c_min = walked->col_first;
  const std::uint32_t c_max = walked->col_last;

  // Cells are flattened as stored; each caller applies Excel's range-vs-direct
  // coercion (SUM / AVERAGE skip TRUE and text found in a range).
  std::vector<Value> out;
  const std::uint64_t total =
      static_cast<std::uint64_t>(r_max - r_min + 1) * static_cast<std::uint64_t>(c_max - c_min + 1);
  // Refuse pathological rectangles before `reserve()`. Excel's logical
  // grid is 1,048,576 rows * 16,384 cols ~= 1.7e10 cells, which would
  // overflow `std::size_t` on a 32-bit WASM build (`size_t` is 32-bit
  // there) and silently truncate the reservation, leaving the inner
  // push-back loop to repeatedly re-allocate / OOM. Capping at 10M cells
  // is still well above any realistic aggregator footprint and rejects
  // `A1:XFD1048576`-shaped inputs uniformly across native and WASM.
  if (total > kMaxRangeExpansionCells) {
    note_unknown_error_origin();
    return ErrorCode::Calc;
  }
  out.reserve(static_cast<std::size_t>(total));
  // Bulk read: one lock acquisition for the whole rectangle instead of two
  // per cell. The sheet was already resolved above, and every coordinate is
  // in bounds, so this reproduces what a per-cell `resolve_ref` would return
  // for literal, phantom and absent cells. Formula cells come back as their
  // cached value and are re-resolved below. Text payloads land in `arena`,
  // the same lifetime the scalar path promises.
  std::vector<std::size_t> formula_indices;
  const ErrorOriginSnapshot origin_before = snapshot_error_origin();
  note_value_reads(*target_sheet, r_min, c_min, r_max, c_max);
  target_sheet->read_range(r_min, r_max, c_min, c_max, arena, out, formula_indices);
  const std::uint32_t width = c_max - c_min + 1U;
  std::optional<std::size_t> overlay_index;
  if (cell_value_overlay_ != nullptr && cell_value_overlay_->within(*target_sheet, r_min, c_min, r_max, c_max)) {
    overlay_index = static_cast<std::size_t>(cell_value_overlay_->row - r_min) * width +
                    static_cast<std::size_t>(cell_value_overlay_->col - c_min);
    out[*overlay_index] = adopt_text_into(arena, *cell_value_overlay_->value);
  }
  for (const std::size_t index : formula_indices) {
    if (overlay_index.has_value() && index == *overlay_index) {
      continue;
    }
    // The walked sheet is the one the qualifier resolves to, so the cycle key and memo see the same target
    // `resolve_ref` would have found, without a second name lookup per cell.
    parser::Reference cell_ref{};
    cell_ref.row = r_min + static_cast<std::uint32_t>(index / width);
    cell_ref.col = c_min + static_cast<std::uint32_t>(index % width);
    // Per-cell error Values (e.g. #DIV/0! from a formula cell, #REF!
    // from a cycle caught by EvalState) are pushed through unchanged so
    // the dispatcher can honour `propagate_errors`. The shared resolver
    // scalarizes ordinary formula references, including 3-D callers.
    out[index] = resolve_cell(*target_sheet, cell_ref, arena, registry);
  }
  // The range arrives as its first error in range order; a later rich read does not stand in for it. Every
  // rich cell of the range carries its own handle; an overlay value is a replacement and carries no detail.
  if (target_sheet->has_error_details()) {
    restore_error_origin(origin_before);
    receive_rich_errors(*target_sheet, r_min, c_min, r_max, c_max, out.data(), overlay_index);
  }
  // Mark only the copied range values. The source sheet/cache remains plain
  // Blank; range-aware consumers still observe the Blank kind, while the
  // terminal grid boundary can project these raw-grid cells to zero.
  for (Value& value : out) {
    if (value.is_blank()) {
      value = Value::blank(BlankGridProjection::kReferenceGridZero);
    }
  }
  set_shape(out_rows, out_cols, r_max - r_min + 1U, c_max - c_min + 1U);
  return out;
}

Expected<DeclaredRect, ErrorCode> EvalContext::declared_range_rect(const parser::Reference& lhs,
                                                                   const parser::Reference& rhs) const {
  if (current_sheet_ == nullptr) {
    return ErrorCode::Name;
  }
  ASSIGN_OR_RETURN(auto effective_sheet, merge_sheet_qualifiers(lhs.sheet, rhs.sheet, workbook_, current_sheet_));
  // The rectangle itself is sheet-independent, but a qualifier naming a
  // sheet the workbook does not hold is still `#REF!` — a shape must not be
  // reported for a reference that cannot be resolved at all.
  ErrorCode sheet_err = ErrorCode::Ref;
  if (resolve_target_sheet(effective_sheet, current_sheet_, workbook_, &sheet_err) == nullptr) {
    return sheet_err;
  }
  return declared_rect(lhs, rhs);
}

WholeAxisExtent EvalContext::shared_whole_axis_extent() const {
  if (whole_axis_scope_ == nullptr) {
    return WholeAxisExtent{};
  }
  if (!whole_axis_scope_->resolved) {
    // Marked first: measuring the arguments expands nothing under this scope.
    whole_axis_scope_->resolved = true;
    whole_axis_scope_->extent =
        eval::shared_whole_axis_extent(*whole_axis_scope_->call, with_whole_axis_scope(nullptr));
  }
  return whole_axis_scope_->extent;
}

Expected<std::optional<DeclaredRect>, ErrorCode> EvalContext::walked_range_rect(const parser::Reference& lhs,
                                                                                const parser::Reference& rhs,
                                                                                const Sheet** out_sheet) const {
  ASSIGN_OR_RETURN(auto walked, walk_range(
                                    lhs, rhs, current_sheet_, workbook_,
                                    [](const void* self) {
                                      return static_cast<const EvalContext*>(self)->shared_whole_axis_extent();
                                    },
                                    this, cell_value_overlay_));
  if (out_sheet != nullptr) {
    *out_sheet = walked.sheet;
  }
  return walked.rect;
}

}  // namespace eval
}  // namespace formulon
