//
// Workbook implementation. Wires the OOXML save path and the embedded
// recalc engine. The `RecalcEngine` is held via `unique_ptr` (PIMPL-style)
// so the public header does not need to include the heavyweight recalc /
// dep-graph headers.

#include "workbook.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "chart/chart_ref.h"
#include "defined_name.h"
#include "drawing/drawing_edit.h"
#include "drawing/slicer_edit.h"
#include "eval/dep_graph.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry.h"
#include "eval/host_functions.h"
#include "eval/host_tokens.h"
#include "eval/iterative_solver.h"
#include "eval/pivot_formula.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/scheduler.h"
#include "external_link.h"
#include "io/auto_filter_xml.h"
#include "io/format_detect.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml_writer.h"
#include "io/sparkline_groups.h"
#include "io/theme_part.h"
#include "io/xlsb/writer.h"
#include "new_workbook_defaults.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/literal_spelling.h"
#include "passthrough_part.h"
#include "phonetic.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_name.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/text_ops.h"
#include "value.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_kind.h"
#include "workbook_sheet_mutation.h"
#include "workbook_theme_package.h"

namespace formulon {
namespace {
using detail::check_cell_target;

void release_host_registrations(eval::HostFunctionTable& table, eval::HostTokenStore& store) {
  for (const auto& entry : table.detach_all()) {
    store.detach_entry(*entry);
  }
  store.flush();
}
}  // namespace

// Range check for a mutator addressing one sheet.
Expected<void, Error> check_sheet_index(std::size_t sheet_index, std::size_t sheet_count) {
  if (sheet_index >= sheet_count) {
    return make_error(FormulonErrorCode::kInvalidArgument, "sheet_index is out of range",
                      "sheet_index=" + std::to_string(sheet_index));
  }
  return Expected<void, Error>::Ok();
}

// The Mac Excel sandbox root a book folder may lie under.
constexpr std::string_view kMacExcelContainerData = "/Library/Containers/com.microsoft.Excel/Data";

std::optional<std::string> app_current_directory(const std::optional<WorkbookLocation>& location) {
  if (!location || !location->directory) {
    return std::nullopt;
  }
  const std::string& folder = *location->directory;
  const std::size_t at = folder.find(kMacExcelContainerData);
  if (at == std::string::npos) {
    return std::nullopt;
  }
  const std::size_t end = at + kMacExcelContainerData.size();
  if (end != folder.size() && folder[end] != '/') {
    return std::nullopt;
  }
  return folder.substr(0, end) + "/Documents";
}

Workbook::Workbook()
    : engine_(std::make_unique<eval::RecalcEngine>()),
      host_functions_(std::make_unique<eval::HostFunctionTable>()),
      host_tokens_(std::make_unique<eval::HostTokenStore>()),
      kind_(WorkbookKind::kXlsx) {
  host_move_check_.store = host_tokens_.get();
  host_move_check_.table = host_functions_.get();
  engine_->host_tokens_ = host_tokens_.get();
}

Workbook::HostMoveCheck::HostMoveCheck(HostMoveCheck&& other) noexcept {
  *this = std::move(other);
}

Workbook::HostMoveCheck& Workbook::HostMoveCheck::operator=(HostMoveCheck&& other) noexcept {
  assert(store == nullptr || store->quiescent());
  assert(other.store == nullptr || other.store->quiescent());
  if (this != &other) {
    if (store != nullptr) {
      release_host_registrations(*table, *store);
    }
    store = std::exchange(other.store, nullptr);
    table = std::exchange(other.table, nullptr);
  }
  return *this;
}

Workbook::Workbook(Workbook&&) noexcept = default;
Workbook& Workbook::operator=(Workbook&&) noexcept = default;
Workbook::~Workbook() {
  if (host_tokens_ == nullptr) {
    return;
  }
  host_tokens_->close();
  release_host_registrations(*host_functions_, *host_tokens_);
}

void Workbook::set_passthrough_parts(std::vector<PassthroughPart> parts) {
  passthrough_parts_ = std::move(parts);
  passthrough_parts_sorted_ = true;
  for (std::size_t i = 1; i < passthrough_parts_.size(); ++i) {
    if (passthrough_parts_[i].path < passthrough_parts_[i - 1U].path) {
      passthrough_parts_sorted_ = false;
      break;
    }
  }
}

Expected<void, Error> Workbook::add_passthrough_part(PassthroughPart part) {
  if (part.path.empty()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "Part path is empty");
  }

  if (passthrough_parts_sorted_) {
    // Readers and most callers hand us path-sorted parts. Locate the insertion
    // point directly; equal paths are rejected before the vector is mutated.
    std::size_t first = 0;
    std::size_t last = passthrough_parts_.size();
    while (first < last) {
      const std::size_t middle = first + (last - first) / 2U;
      if (passthrough_parts_[middle].path < part.path) {
        first = middle + 1U;
      } else {
        last = middle;
      }
    }
    if (first < passthrough_parts_.size() && passthrough_parts_[first].path == part.path) {
      return make_error(FormulonErrorCode::kInvalidArgument, "Part is already present", "path=" + part.path);
    }
    passthrough_parts_.insert(passthrough_parts_.begin() + static_cast<std::ptrdiff_t>(first), std::move(part));
    return Expected<void, Error>::Ok();
  }

  // A caller may intentionally hand over an unsorted list through the setter.
  // Preserve the old append-then-stable-sort behaviour for that one fallback
  // path, and only mark the invariant restored after the successful sort.
  for (const PassthroughPart& existing : passthrough_parts_) {
    if (existing.path == part.path) {
      return make_error(FormulonErrorCode::kInvalidArgument, "Part is already present", "path=" + part.path);
    }
  }
  passthrough_parts_.push_back(std::move(part));
  sort_passthrough_parts(passthrough_parts_);
  passthrough_parts_sorted_ = true;
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::erase_passthrough_parts(std::vector<std::uint8_t> tombstones) {
  if (tombstones.size() != passthrough_parts_.size()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "Tombstone mask size does not match the part count");
  }
  auto write = passthrough_parts_.begin();
  for (std::size_t i = 0; i < passthrough_parts_.size(); ++i) {
    if (tombstones[i] != 0U) {
      continue;
    }
    auto read = passthrough_parts_.begin() + static_cast<std::ptrdiff_t>(i);
    if (write != read) {
      *write = std::move(*read);
    }
    ++write;
  }
  passthrough_parts_.erase(write, passthrough_parts_.end());
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::replace_passthrough_part(std::string_view path, std::vector<std::uint8_t> bytes) {
  for (PassthroughPart& existing : passthrough_parts_) {
    if (existing.path == path) {
      if (!existing.shared_strings.empty()) {
        return make_error(FormulonErrorCode::kInvalidArgument, "The part's shared-string references cannot be replaced",
                          "path=" + std::string(path));
      }
      existing.bytes = std::move(bytes);
      return Expected<void, Error>::Ok();
    }
  }
  return make_error(FormulonErrorCode::kInvalidArgument, "No part has that path", "path=" + std::string(path));
}

void Workbook::add_workbook_relationship(std::string type, std::string target) {
  for (const UnknownRelationship& rel : unknown_workbook_rels_) {
    if (!rel.target_external && rel.type == type && rel.target == target) {
      return;
    }
  }
  UnknownRelationship rel;
  rel.type = std::move(type);
  rel.target = std::move(target);
  unknown_workbook_rels_.push_back(std::move(rel));
}

LoadedTheme Workbook::load_theme() const {
  return io::load_theme(*this);
}

Expected<void, Error> Workbook::set_theme_colors(const ThemeColors& colors) {
  return io::set_theme_colors(*this, colors);
}

Expected<void, Error> Workbook::set_theme_fonts(const ThemeFonts& fonts) {
  return io::set_theme_fonts(*this, fonts);
}

Expected<void, Error> Workbook::check_set_theme_fonts() const {
  return io::check_theme_fonts(*this, true, true);
}

Expected<void, Error> Workbook::set_theme_script_font(bool major, std::string_view script, std::string_view typeface) {
  return io::set_theme_script_font(*this, major, script, typeface);
}

Expected<void, Error> Workbook::check_set_theme_script_font(bool major, std::string_view script,
                                                            std::string_view typeface) const {
  return io::check_theme_script_font(*this, major, script, typeface);
}

Expected<void, Error> Workbook::reset_theme() {
  return io::reset_theme(*this);
}

Expected<void, Error> Workbook::apply_theme(const std::uint8_t* data, std::size_t size) {
  return io::apply_theme_package(*this, data, size);
}

Expected<void, Error> Workbook::check_apply_theme(const std::uint8_t* data, std::size_t size) const {
  return io::check_theme_package(*this, data, size);
}

Expected<void, Error> Workbook::check_remove_drawing(std::size_t sheet, std::uint32_t object_id) const {
  return formulon::check_remove_drawing(*this, sheet, object_id);
}

Expected<void, Error> Workbook::check_add_slicer(std::size_t sheet, std::size_t table_index, std::size_t column,
                                                 const SlicerSpec& spec) const {
  auto checked = formulon::check_add_slicer(*this, sheet, table_index, column, spec);
  if (!checked) {
    return checked.error();
  }
  return Expected<void, Error>::Ok();
}

Expected<std::vector<std::uint8_t>, Error> Workbook::save_theme() const {
  return io::save_theme_package(*this);
}

namespace {

/// OOXML pattern ordinal for `gray125`.
constexpr std::uint8_t kFillPatternGray125 = 17U;

/// Fills `styles` with the minimum style table Excel puts in a new
/// workbook.
///
/// Leaving the table empty is representable — the writer synthesises a
/// single default record per section when it sees one — but the synthesis
/// stops the moment a caller appends anything. A caller that adds one fill
/// therefore lands it at `fills[0]`, taking the slot Excel reserves for
/// `none`, and every `fillId` in the file shifts by one relative to what
/// Excel expects. The same trap applies to fonts and borders, and it is
/// only visible after the file reaches Excel.
///
/// Seeding also makes index 0 a usable template: `get_font(0)` returns the
/// default font, so "copy the default and change the size" works without a
/// separate partial-input type.
void seed_default_styles(StylesTable& styles) {
  FontRecord font;
  font.name = "Calibri";
  font.size = 11.0;
  font.has_family = true;
  font.family = 2U;
  styles.fonts.push_back(std::move(font));

  // Excel reserves the first two fills and never renders either: `none` is
  // the no-fill default every unstyled cell points at, and `gray125` is a
  // legacy placeholder it writes unconditionally.
  styles.fills.push_back(FillRecord{});
  FillRecord gray125;
  gray125.pattern = kFillPatternGray125;
  styles.fills.push_back(std::move(gray125));

  styles.borders.emplace_back();
  styles.cell_style_xfs.push_back(CellXf{});
  styles.cell_xfs.push_back(CellXf{});

  CellStyleRecord normal;
  normal.name = "Normal";
  normal.xf_id = 0U;
  normal.builtin_id = 0U;
  styles.cell_styles.push_back(std::move(normal));
}

}  // namespace

Workbook Workbook::create() {
  Workbook wb;
  wb.sheets_.emplace_back(Sheet{std::string("Sheet1")});
  // A new workbook's only sheet is its selected tab, as in an Excel-made one.
  wb.sheets_.front().mutable_view().tab_selected = true;
  seed_default_styles(wb.styles_);
  wb.stamp_new_workbook_calc_properties();
  return wb;
}

Workbook Workbook::create_for_profile(const ExcelProfile& profile) {
  Workbook wb;
  wb.excel_profile_ = profile;
  wb.new_sheet_profile_ = profile;
  wb.sheets_.emplace_back(Sheet{std::string(new_workbook_defaults(profile.locale).sheet_name)});
  wb.sheets_.front().mutable_view().tab_selected = true;
  seed_default_styles(wb.styles_);
  apply_new_workbook_defaults(profile, wb.styles_, wb.sheets_.front());
  wb.stamp_new_workbook_calc_properties();
  return wb;
}

Workbook Workbook::create_empty() {
  // No default sheet; callers are expected to populate via add_sheet().
  // The style table is seeded all the same: the reserved-slot trap that
  // `seed_default_styles` documents is a property of appending to an empty
  // table, not of having a sheet, so both construction paths must hand the
  // caller a table whose reserved entries are already taken. A reader that
  // builds on top of this replaces the whole table with the one it parsed.
  Workbook wb;
  seed_default_styles(wb.styles_);
  wb.stamp_new_workbook_calc_properties();
  return wb;
}

void Workbook::stamp_new_workbook_calc_properties() {
  file_version_xml_ = std::string(new_workbook_file_version_xml(excel_profile_.host));
  calc_options_.has_calc_id = true;
  calc_options_.calc_id = kCurrentExcelCalcId;
  calc_features_ = new_workbook_calc_features();
}

std::string_view Workbook::intern_text(std::string_view text) {
  text_storage_.emplace_back(text.data(), text.size());
  return std::string_view(text_storage_.back());
}

const Sheet* Workbook::sheet_by_name(std::string_view name) const noexcept {
  const std::size_t index = sheet_index_by_name(name);
  return index == kNoSheet ? nullptr : &sheets_[index];
}

std::size_t Workbook::sheet_index_by_name(std::string_view name) const noexcept {
  return detail::find_sheet_index(sheets_, name);
}

std::size_t Workbook::approximate_memory_bytes() const noexcept {
  // Per-row cost of the cell store's hash map beyond the row's arrays: one
  // node holding the key and the `RowCells` header (two vectors and the
  // style-run pointer, 56 B on 64-bit), plus the bucket slot pointing at it. A constant is enough — the
  // figure is a pressure signal, and no standard library exposes its real
  // per-node overhead.
  constexpr std::size_t kRowNodeOverheadBytes = sizeof(std::uint32_t) + 2U * sizeof(void*) + sizeof(RowCells);

  std::size_t total = sizeof(Workbook);

  for (const Sheet& sheet_ref : sheets_) {
    total += sizeof(Sheet) + sheet_ref.name().capacity();
    for (const auto& [row, cells] : sheet_ref.rows()) {
      (void)row;
      total += kRowNodeOverheadBytes + cells.capacity_bytes();
      for (const auto& [col, cell] : cells) {
        (void)col;
        total += cell.formula_text.capacity();
        total += cell.phonetic_runs.capacity() * sizeof(PhoneticRun);
        for (const PhoneticRun& run : cell.phonetic_runs) {
          total += run.text.capacity();
        }
        if (cell.cached_text_owned != nullptr) {
          total += sizeof(std::string) + cell.cached_text_owned->capacity();
        }
      }
    }
  }

  // Every `Text` value in the workbook is a view into this deque, so the
  // cell walk above deliberately does not add string payloads a second
  // time.
  for (const std::string& text : text_storage_) {
    total += sizeof(std::string) + text.capacity();
  }

  for (const PassthroughPart& part : passthrough_parts_) {
    total += sizeof(PassthroughPart) + part.path.capacity() + part.content_type.capacity() + part.bytes.capacity();
  }

  for (const DefinedName& name : defined_names_.entries()) {
    total += sizeof(DefinedName) + name.name.capacity() + name.formula.capacity() + name.comment.capacity();
  }

  total += workbook_pr_xml_.capacity() + book_views_xml_.capacity() + workbook_protection_xml_.capacity();

  return total;
}

void Workbook::add_pivot_cache(std::unique_ptr<pivot::PivotCache> cache) {
  if (cache == nullptr) {
    return;
  }
  pivot_caches_.push_back(std::move(cache));
}

const pivot::PivotCache* Workbook::find_pivot_cache(std::uint32_t cache_id) const noexcept {
  for (const std::unique_ptr<pivot::PivotCache>& c : pivot_caches_) {
    if (c != nullptr && c->cache_id() == cache_id) {
      return c.get();
    }
  }
  return nullptr;
}

void Workbook::parse_pivot_cache_formulas(const pivot::PivotCache& cache, pivot::ParsedCacheFormulas* out) {
  std::optional<eval::ScopedEvalProfile> profile_scope;
  if (!eval::eval_profile_scope_active()) {
    profile_scope.emplace(default_excel_profile());
  }
  const auto parse = [&cache](const std::string& formula, std::optional<std::size_t> item_field,
                              std::optional<pivot::ParsedFormula>* slot) {
    pivot::ParsedFormula parsed;
    if (eval::parse_pivot_formula(formula, pivot::FormulaScope{&cache, item_field}, &parsed)) {
      slot->emplace(std::move(parsed));
    }
  };
  out->fields.clear();
  out->fields.resize(cache.fields().size());
  for (std::size_t i = 0; i < cache.fields().size(); ++i) {
    if (cache.fields()[i].formula) {
      parse(*cache.fields()[i].formula, std::nullopt, &out->fields[i]);
    }
  }
  out->items.clear();
  out->items.resize(cache.calculated_items().size());
  for (std::size_t i = 0; i < cache.calculated_items().size(); ++i) {
    const pivot::PivotCalculatedItem& item = cache.calculated_items()[i];
    parse(item.formula, item.cache_field_index, &out->items[i]);
  }
}

Expected<std::vector<std::uint8_t>, Error> Workbook::save() const {
  return save_as(WorkbookFormat::Ooxml);
}

Expected<std::vector<std::uint8_t>, Error> Workbook::save_as(WorkbookFormat format) const {
  switch (format) {
    case WorkbookFormat::Ooxml:
      return io::write_ooxml(*this);
    case WorkbookFormat::Xlsb:
      return io::xlsb::write_xlsb(*this);
    case WorkbookFormat::Unknown:
      break;
  }
  return make_error(FormulonErrorCode::kInvalidArgument, "format is not a supported save format",
                    "context=workbook_save_as");
}

namespace {

// A recalc or host callback on this thread may hold the engine mutex, so a nested pass is refused before locking.
std::optional<Error> recalc_reentry_error(const char* what) {
  if (!eval::detail::in_engine_reentry_scope()) {
    return std::nullopt;
  }
  return make_error(FormulonErrorCode::kGraphRecalcReentrant,
                    std::string("Workbook::") + what + " called from inside a recalc or a host function callback",
                    "the engine does not support nested recalc; the inner call is rejected");
}

void accumulate_stats(eval::RecalcStats& total, const eval::RecalcStats& pass) {
  total.cells_evaluated += pass.cells_evaluated;
  total.volatile_cells += pass.volatile_cells;
  total.cycle_cells += pass.cycle_cells;
  total.iterative_cells += pass.iterative_cells;
  total.observed_cells += pass.observed_cells;
}

void accumulate_stats(eval::SchedulerStats& total, const eval::SchedulerStats& pass) {
  total.cells_evaluated += pass.cells_evaluated;
  total.sccs_processed += pass.sccs_processed;
  total.scc_nodes_considered += pass.scc_nodes_considered;
  total.parallel_steps += pass.parallel_steps;
  total.serial_fallback_steps += pass.serial_fallback_steps;
  total.cycle_recoveries += pass.cycle_recoveries;
  total.worker_threads_started += pass.worker_threads_started;
  total.worker_threads_used += pass.worker_threads_used;
}

}  // namespace

bool Workbook::has_dirty_cells() const {
  // A nested call may already hold the mutex; the engine rejects it as re-entrant.
  if (eval::detail::in_engine_reentry_scope()) {
    return false;
  }
  // Another thread's mutation writes the dirty set under the engine mutex.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return engine_->dirty().size() != 0U || host_tokens_->has_posts();
}

void Workbook::drain_host_results() {
  host_tokens_->drain(*engine_, picture_table_);
}

void Workbook::finish_host_recalc() {
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    if (engine_->dirty().size() == 0U) {
      host_tokens_->sweep();
    }
  }
  host_tokens_->flush();
}

void Workbook::invalidate_completed_host_calls() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  host_tokens_->invalidate_completed();
  mark_all_formulas_dirty_locked(sheets_, engine_->locked_mutator());
}

bool Workbook::counts_edits() {
  if (engine_->resolve_closure_candidates(*this)) {
    cycle_close_pending_ = true;
  }
  return cycle_close_pending_ || engine_->has_cycle_state();
}

EditCalcCounters Workbook::edit_calc_counters() const {
  return {edit_settles_, edit_passes_, engine_->closure_visits()};
}

void Workbook::inject_calc_failures_for_testing(std::uint32_t count) {
  engine_->inject_calc_failures_for_testing(count);
}

std::optional<Error> Workbook::edit_batch_error(const char* what) const {
  if (!edit_batch_open_) {
    return std::nullopt;
  }
  return make_error(FormulonErrorCode::kPreconditionFailed,
                    std::string("Workbook::") + what + " is not available inside an edit batch",
                    "an edit batch admits cell writes only until it ends");
}

Expected<void, Error> Workbook::begin_counted_edit(const eval::FunctionRegistry& registry, EditSettle settle) {
  if (auto reentry = recalc_reentry_error("begin_counted_edit")) {
    return *reentry;
  }
  if (auto batch = edit_batch_error("begin_counted_edit")) {
    return *batch;
  }
  calc_aborted_ = false;
  if (settle != EditSettle::kNever && calc_mode_ != CalcMode::kManual && has_dirty_cells() &&
      (counts_edits() || settle == EditSettle::kBeforeClosing)) {
    ++edit_settles_;
    (void)calculate(registry, {"begin_counted_edit", false, CyclePass::kSkip});
  }
  dirty_marks_before_edit_ = engine_->dirty_mark_count();
  return {};
}

Expected<void, Error> Workbook::finish_counted_edit(const eval::FunctionRegistry& registry, EditPasses passes,
                                                    bool applied) {
  // An aborted settle ends calculation for this edit; its cells stay dirty.
  if (calc_mode_ == CalcMode::kManual || calc_aborted_) {
    return {};
  }
  const bool dirtied = engine_->dirty_mark_count() != dirty_marks_before_edit_;
  if (!applied) {
    if (dirtied && counts_edits() && has_dirty_cells()) {
      ++edit_settles_;
      (void)calculate(registry, {"finish_counted_edit", false, CyclePass::kSkip});
    }
    return {};
  }
  if (counts_edits()) {
    const unsigned count = passes.if_dirtied ? (dirtied ? 1U : 0U) : passes.fixed;
    for (unsigned pass = 0; pass < count && !calc_aborted_; ++pass) {
      ++edit_passes_;
      RETURN_IF_ERROR(calculate(registry, {"finish_counted_edit", false, CyclePass::kRun}));
    }
  }
  return {};
}

Expected<void, Error> Workbook::begin_cell_edit(const eval::FunctionRegistry& registry, EditSettle settle) {
  if (!edit_batch_open_) {
    return begin_counted_edit(registry, settle);
  }
  if (auto reentry = recalc_reentry_error("begin_cell_edit")) {
    return *reentry;
  }
  return {};
}

Expected<void, Error> Workbook::finish_cell_edit(const eval::FunctionRegistry& registry, EditPasses passes,
                                                 bool applied) {
  if (edit_batch_open_) {
    return {};
  }
  return finish_counted_edit(registry, passes, applied);
}

Expected<void, Error> Workbook::begin_edit_batch(const eval::FunctionRegistry& registry) {
  if (auto reentry = recalc_reentry_error("begin_edit_batch")) {
    return *reentry;
  }
  if (edit_batch_open_) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "Workbook::begin_edit_batch called inside an edit batch",
                      "edit batches do not nest");
  }
  RETURN_IF_ERROR(begin_counted_edit(registry, EditSettle::kWhenCounting));
  edit_batch_open_ = true;
  edit_batch_entries_.clear();
  return {};
}

Expected<void, Error> Workbook::end_edit_batch(const eval::FunctionRegistry& registry) {
  if (auto reentry = recalc_reentry_error("end_edit_batch")) {
    return *reentry;
  }
  if (!edit_batch_open_) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "Workbook::end_edit_batch called without an edit batch",
                      "begin_edit_batch opens one");
  }
  edit_batch_open_ = false;
  const std::vector<EnteredCell> entries = std::move(edit_batch_entries_);
  edit_batch_entries_.clear();
  if (calc_mode_ == CalcMode::kManual) {
    // Every write lands first, then each entered formula reads what the batch left, as a range write does.
    for (const EnteredCell& entry : entries) {
      RETURN_IF_ERROR(evaluate_formula_entry(registry, entry.sheet, entry.row, entry.col));
    }
  }
  return finish_counted_edit(registry, EditPasses{1U, false}, true);
}

Expected<void, Error> Workbook::finish_formula_entry(const eval::FunctionRegistry& registry, bool applied,
                                                     std::size_t sheet_index, const MergeRange& anchors) {
  if (calc_mode_ != CalcMode::kManual || !applied) {
    return finish_cell_edit(registry, EditPasses{1U, false}, applied);
  }
  if (auto reentry = recalc_reentry_error("finish_formula_entry")) {
    return *reentry;
  }
  for (std::uint32_t row = anchors.first_row; row <= anchors.last_row; ++row) {
    for (std::uint32_t col = anchors.first_col; col <= anchors.last_col; ++col) {
      const Cell* cell = sheets_[sheet_index].cell_at(row, col);
      if (cell == nullptr || cell->formula_text.empty()) {
        continue;
      }
      if (edit_batch_open_) {
        edit_batch_entries_.push_back(EnteredCell{sheet_index, row, col});
      } else {
        RETURN_IF_ERROR(evaluate_formula_entry(registry, sheet_index, row, col));
      }
    }
  }
  return {};
}

Expected<void, Error> Workbook::evaluate_formula_entry(const eval::FunctionRegistry& registry, std::size_t sheet_index,
                                                       std::uint32_t row, std::uint32_t col) {
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  const HostRecalcExit exit{*this};
  return engine_->evaluate_entered_cell(*this, registry, make_node(sheet_index, row, col));
}

Expected<void, Error> Workbook::calculate(const eval::FunctionRegistry& registry, const CalcRequest& request) {
  if (auto reentry = recalc_reentry_error(request.entry)) {
    return *reentry;
  }
  if (auto batch = edit_batch_error(request.entry)) {
    return *batch;
  }
  if (engine_->consume_calc_failure_for_testing()) {
    return make_error(FormulonErrorCode::kGraphScheduleFailed, "Calculation failed before evaluation");
  }
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  settle_pivot_refresh_on_load(registry);
  const eval::RecalcEngine::HostFailureLog::Scope failures(this);
  const HostRecalcExit exit{*this};
  drain_host_results();
  if (request.full) {
    invalidate_completed_host_calls();
  }
  if (request.parallel != nullptr) {
    eval::SchedulerStats pass_stats;
    const auto result = recalc_parallel_impl(registry, *request.parallel, &pass_stats, request.cycle_pass);
    if (request.stats != nullptr) {
      accumulate_stats(*request.stats, pass_stats);
    }
    RETURN_IF_ERROR(result);
  } else {
    auto result = recalc_impl(registry, request.cycle_pass);
    if (!result) {
      return result.error();
    }
    if (request.recalc_stats != nullptr) {
      accumulate_stats(*request.recalc_stats, result.value());
    }
  }
  cycle_close_pending_ = false;
  engine_->discard_closure_candidates();
  return {};
}

Expected<void, Error> Workbook::calculate_explicit(const eval::FunctionRegistry& registry, const CalcRequest& request) {
  if (auto reentry = recalc_reentry_error(request.entry)) {
    if (request.stats != nullptr && !request.full) {
      *request.stats = {};
    }
    return *reentry;
  }
  if (request.stats != nullptr) {
    *request.stats = {};
  }
  if (auto batch = edit_batch_error(request.entry)) {
    return *batch;
  }
  calc_aborted_ = false;
  if (request.cycle_pass == CyclePass::kRun && calc_mode_ != CalcMode::kManual && counts_edits() && has_dirty_cells()) {
    CalcRequest settle = request;
    settle.full = false;
    settle.cycle_pass = CyclePass::kSkip;
    ++edit_settles_;
    RETURN_IF_ERROR(calculate(registry, settle));
    // An aborted settle ends the call: the explicit pass does not run.
    if (calc_aborted_) {
      return {};
    }
  }
  return calculate(registry, request);
}

Expected<eval::RecalcStats, Error> Workbook::recalc(const eval::FunctionRegistry& registry, CyclePass pass) {
  eval::RecalcStats stats;
  RETURN_IF_ERROR(calculate_explicit(registry, {"recalc", false, pass, nullptr, &stats}));
  return stats;
}

Expected<eval::RecalcStats, Error> Workbook::recalc_impl(const eval::FunctionRegistry& registry, CyclePass pass) {
  // A write that dirtied only a data table's header or input cell evaluates nothing, yet changes the table.
  const bool had_dirty = has_dirty_cells();
  const std::size_t blocked = blocked_pivot_count();
  auto result = engine_->recalc(*this, registry, pass);
  if (!result) {
    return result;
  }
  // An aborted solve ends calculation for the call: no data tables, no follow-up rounds.
  if (engine_->progress_aborted()) {
    calc_aborted_ = true;
    return result;
  }
  RETURN_IF_ERROR(recalc_data_tables_after_pass(had_dirty || result.value().cells_evaluated != 0U, registry));
  // A blocked report projected after the pass changes cells its dependents read; each extra pass is bounded.
  for (std::size_t rounds = blocked + 1U; rounds > 0U && settle_blocked_pivots() > 0U; --rounds) {
    auto again = engine_->recalc(*this, registry, CyclePass::kSkip);
    if (!again) {
      return again;
    }
    if (engine_->progress_aborted()) {
      calc_aborted_ = true;
      return result;
    }
    RETURN_IF_ERROR(recalc_data_tables_after_pass(true, registry));
  }
  // A pass that leaves nothing to compute completes the book, as Excel's calculate does.
  if (!has_dirty_cells()) {
    calc_options_.calc_completed = true;
  }
  return result;
}

Expected<void, Error> Workbook::ensure_calculated(const eval::FunctionRegistry& registry) {
  // Inside a recalc or host callback a Manual book still reads as it stands; any other read is refused unlocked.
  if (eval::detail::in_engine_reentry_scope()) {
    if (calc_mode_ == CalcMode::kManual) {
      return {};
    }
    return *recalc_reentry_error("ensure_calculated");
  }
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  settle_pivot_refresh_on_load(registry);
  if (calc_mode_ == CalcMode::kManual) {
    return {};
  }
  if (auto batch = edit_batch_error("ensure_calculated")) {
    return *batch;
  }
  if (!has_dirty_cells()) {
    return {};
  }
  return calculate(registry, {"ensure_calculated", false, CyclePass::kSkip});
}

Expected<void, Error> Workbook::recalc_parallel(const eval::FunctionRegistry& registry,
                                                const eval::SchedulerConfig& cfg, eval::SchedulerStats* stats) {
  return calculate_explicit(registry, {"recalc_parallel", false, CyclePass::kRun, &cfg, nullptr, stats});
}

Expected<void, Error> Workbook::recalc_parallel_impl(const eval::FunctionRegistry& registry,
                                                     const eval::SchedulerConfig& cfg, eval::SchedulerStats* stats,
                                                     CyclePass pass) {
  eval::SchedulerStats local_stats;
  eval::SchedulerStats& pass_stats = stats != nullptr ? *stats : local_stats;
  const bool had_dirty = has_dirty_cells();
  const std::size_t blocked = blocked_pivot_count();
  RETURN_IF_ERROR(eval::recalc_parallel_impl(*this, registry, cfg, &pass_stats, *engine_, pass));
  if (engine_->progress_aborted()) {
    calc_aborted_ = true;
    return Expected<void, Error>::Ok();
  }
  RETURN_IF_ERROR(recalc_data_tables_after_pass(had_dirty || pass_stats.cells_evaluated != 0U, registry));
  for (std::size_t rounds = blocked + 1U; rounds > 0U && settle_blocked_pivots() > 0U; --rounds) {
    eval::SchedulerStats again;
    RETURN_IF_ERROR(eval::recalc_parallel_impl(*this, registry, cfg, &again, *engine_, CyclePass::kSkip));
    if (engine_->progress_aborted()) {
      calc_aborted_ = true;
      return Expected<void, Error>::Ok();
    }
    RETURN_IF_ERROR(recalc_data_tables_after_pass(true, registry));
  }
  if (!has_dirty_cells()) {
    calc_options_.calc_completed = true;
  }
  return Expected<void, Error>::Ok();
}

Expected<eval::RecalcStats, Error> Workbook::recalc_full(const eval::FunctionRegistry& registry) {
  eval::RecalcStats stats;
  RETURN_IF_ERROR(calculate_explicit(registry, {"recalc_full", true, CyclePass::kRun, nullptr, &stats}));
  return stats;
}

Expected<void, Error> Workbook::recalc_full_parallel(const eval::FunctionRegistry& registry,
                                                     const eval::SchedulerConfig& cfg, eval::SchedulerStats* stats) {
  return calculate_explicit(registry, {"recalc_full_parallel", true, CyclePass::kRun, &cfg, nullptr, stats});
}

namespace {

void invalidate_context_dependent_state_locked(std::vector<Sheet>& sheets,
                                               const eval::RecalcEngine::LockedMutator& mutator) {
  for (Sheet& sheet : sheets) {
    for (const std::unique_ptr<pivot::PivotTable>& table : sheet.mutable_pivot_tables()) {
      if (table == nullptr) {
        continue;
      }
      table->clear_last_result();
      table->clear_span_authored();
    }
  }
  mark_all_formulas_dirty_locked(sheets, mutator);
}

}  // namespace

void Workbook::set_excel_profile(ExcelProfile profile) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (same_profile(excel_profile_, profile)) {
    return;
  }
  excel_profile_ = profile;
  io::resolve_scheme_font_names(*this);
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

Expected<void, Error> Workbook::check_compatibility_version(std::uint32_t version) {
  if (version < 1U || version > 3U) {
    return make_error(FormulonErrorCode::kInvalidArgument, "version must be 1, 2 or 3");
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_compatibility_version(std::uint32_t version) {
  RETURN_IF_ERROR(check_compatibility_version(version));
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (version == compatibility_version()) {
    return Expected<void, Error>::Ok();
  }
  if (!compat_set_version_.has_value() && !compat_warn_below_version_.has_value()) {
    compat_warn_below_version_ = 2U;
  }
  const TextIndexUnit previous_unit = text_index_unit();
  compat_set_version_ = version;
  if (text_index_unit() != previous_unit) {
    invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
  }
  return Expected<void, Error>::Ok();
}

void Workbook::set_iterative_options(IterativeOptions opts) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const IterativeOptions previous = engine_->iterative_options();
  const bool changed = previous.enabled != opts.enabled || previous.max_iterations != opts.max_iterations ||
                       previous.max_change != opts.max_change;
  engine_->set_iterative_options(opts);
  if (changed) {
    mark_all_formulas_dirty_locked(sheets_, engine_->locked_mutator());
  }
}

void Workbook::set_date1904(bool value) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (date1904_ == value) {
    return;
  }
  date1904_ = value;
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

void Workbook::set_pinned_now(date_time::CivilTime value) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (pinned_now_.has_value() && date_time::same_civil_time(*pinned_now_, value)) {
    return;
  }
  pinned_now_ = value;
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

void Workbook::clear_pinned_now() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (!pinned_now_.has_value()) {
    return;
  }
  pinned_now_.reset();
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

const IterativeOptions& Workbook::iterative_options() const noexcept {
  return engine_->iterative_options();
}

Expected<eval::RecalcStats, Error> Workbook::partial_recalc(const eval::FunctionRegistry& registry,
                                                            const eval::SheetCellRange& viewport) {
  if (auto reentry = recalc_reentry_error("partial_recalc")) {
    return *reentry;
  }
  if (auto batch = edit_batch_error("partial_recalc")) {
    return *batch;
  }
  const eval::RecalcEngine::HostFailureLog::Scope failures(this);
  const HostRecalcExit exit{*this};
  drain_host_results();
  return engine_->partial_recalc(*this, registry, viewport);
}

void Workbook::set_iterative_progress(eval::IterativeProgressCb cb, void* user_data) noexcept {
  engine_->set_iterative_progress(cb, user_data);
}

void Workbook::mark_row_visibility_dependents_dirty() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  mark_row_visibility_dependents_dirty_locked(sheets_, engine_->locked_mutator(), defined_names_);
}

void Workbook::mark_all_formulas_dirty() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  mark_all_formulas_dirty_locked(sheets_, engine_->locked_mutator());
}

void Workbook::mark_pivot_data_readers_dirty() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  engine_->locked_mutator().mark_pivot_data_readers_dirty();
}

void Workbook::respell_loaded_formulas(ExcelLocale locale, const std::vector<LoadedNameFold>& folds) {
  for (std::size_t i = 0; i < defined_names_.entries().size(); ++i) {
    std::string ordered =
        parser::order_area_corners(eval::order_loaded_qualifiers(*this, defined_names_.entries()[i].formula));
    if (ordered != defined_names_.entries()[i].formula) {
      defined_names_.formula(i) = std::move(ordered);
    }
  }
  for (Sheet& sheet : sheets_) {
    for (cf::ConditionalFormat& format : sheet.mutable_conditional_formats()) {
      for (cf::CFRule& rule : format.rules) {
        for (std::optional<std::string>* text : {&rule.formula1, &rule.formula2}) {
          if (text->has_value()) {
            **text = parser::order_area_corners(eval::order_loaded_qualifiers(*this, **text));
          }
        }
      }
    }
    for (DataValidation& validation : sheet.mutable_validations()) {
      validation.formula1 = parser::order_area_corners(eval::order_loaded_sheet_spans(*this, validation.formula1));
      validation.formula2 = parser::order_area_corners(eval::order_loaded_sheet_spans(*this, validation.formula2));
    }
  }
  for (TableMetadata& table : tables_) {
    for (TableColumn& column : table.columns) {
      column.calculated_column_formula =
          parser::order_area_corners(eval::order_loaded_qualifiers(*this, column.calculated_column_formula));
      column.totals_row_formula =
          parser::order_area_corners(eval::order_loaded_qualifiers(*this, column.totals_row_formula));
    }
  }
  for (std::size_t index = 0; index < sheets_.size(); ++index) {
    Sheet& sheet = sheets_[index];
    for (const CellAddress address : sheet.all_formula_cells()) {
      const Cell* cell = sheet.cell_at(address.row, address.col);
      if (cell == nullptr) {
        continue;
      }
      std::string text = eval::spell_loaded_cell_formula(*this, index, locale, folds, cell->formula_text);
      if (text != cell->formula_text) {
        rewrite_cell_formula_text(sheet, address.row, address.col, std::move(text), kept_tree_bytes_);
      }
    }
  }
}

bool Workbook::keeps_cached_values_on_open() const noexcept {
  return calc_mode_ == CalcMode::kManual ||
         (!calc_options_.full_calc_on_load && calc_options_.has_calc_id &&
          calc_options_.calc_id == kCurrentExcelCalcId && !file_version_xml_.empty() &&
          calc_features_trust_cached_values(calc_features_));
}

void Workbook::apply_loaded_recalc_marks(const std::vector<std::vector<CellAddress>>& marked) {
  // Every sheet written through `set_loaded_cell_formula` has had the file's dynamic-array marks applied.
  assert(std::none_of(sheets_awaiting_dynamic_array_marks_.begin(), sheets_awaiting_dynamic_array_marks_.end(),
                      [](bool awaiting) { return awaiting; }));
  sheets_awaiting_dynamic_array_marks_.clear();
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  std::unordered_set<eval::CellNodeId, eval::CellNodeIdHash> marked_formulas;
  assert(marked.size() <= sheets_.size());
  for (std::size_t sheet_idx = 0; sheet_idx < marked.size(); ++sheet_idx) {
    const Sheet& sheet = sheets_[sheet_idx];
    for (const CellAddress& at : marked[sheet_idx]) {
      const Cell* cell = sheet.cell_at(at.row, at.col);
      if (cell != nullptr && !cell->formula_text.empty()) {
        marked_formulas.insert(make_node(sheet_idx, at.row, at.col));
      }
    }
  }
  // A cell formula calling a volatile function without the mark recalculates an automatic book whole.
  bool unmarked_volatile_call = false;
  for (std::size_t sheet_idx = 0; sheet_idx < loaded_volatile_calls_.size(); ++sheet_idx) {
    for (const CellAddress& at : loaded_volatile_calls_[sheet_idx]) {
      unmarked_volatile_call =
          unmarked_volatile_call || marked_formulas.count(make_node(sheet_idx, at.row, at.col)) == 0U;
    }
  }
  loaded_volatile_calls_.clear();
  opens_with_recalc_ = !keeps_cached_values_on_open() || (calc_mode_ != CalcMode::kManual && unmarked_volatile_call);
  mutator.install_loaded_cycle_state(marked_formulas);
  mutator.discard_closure_candidates();
  if (opens_with_recalc_) {
    cycle_close_pending_ = mutator.has_graph_cycle();
    return;
  }
  mutator.clear_dirty();
  mutator.seed_volatile_marks(marked_formulas);
  // An automatic book trusted at open leaves its cycles alone until something calculates them.
  if (calc_mode_ != CalcMode::kManual) {
    mutator.hold_kept_cycles();
  }
  for (std::size_t sheet_idx = 0; sheet_idx < sheets_.size(); ++sheet_idx) {
    const Sheet& sheet = sheets_[sheet_idx];
    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        if (!cell.formula_text.empty() && cell.cached_value.is_blank()) {
          mutator.mark_dirty(make_node(sheet_idx, row, col));
        }
      }
    }
  }
  for (const eval::CellNodeId cell : marked_formulas) {
    mutator.mark_seed_dirty(cell);
  }
}

std::vector<Workbook::SavedRecalcMarks> Workbook::saved_recalc_marks() const {
  std::vector<SavedRecalcMarks> out(sheets_.size());
  const auto is_formula = [&](const eval::CellNodeId& node) {
    const Cell* cell = node.sheet_id < sheets_.size() ? sheets_[node.sheet_id].cell_at(node.row, node.col) : nullptr;
    return cell != nullptr && !cell->formula_text.empty();
  };
  std::vector<eval::CellNodeId> cycle;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets_.size(); ++sheet_idx) {
    cycle.clear();
    engine_->cycle_mark_cells(static_cast<std::uint32_t>(sheet_idx), &cycle);
    for (const eval::CellNodeId& node : cycle) {
      if (is_formula(node)) {
        out[sheet_idx].cycle.insert(CellAddress{node.row, node.col});
      }
    }
  }
  for (const eval::CellNodeId& node : engine_->volatile_closure()) {
    if (is_formula(node)) {
      const CellAddress at{node.row, node.col};
      if (out[node.sheet_id].cycle.count(at) == 0U) {
        out[node.sheet_id].volatile_chain.insert(at);
      }
    }
  }
  if (calc_mode_ != CalcMode::kAuto || keeps_cached_values_on_open()) {
    for (const eval::CellNodeId& node : engine_->stale_cells()) {
      if (is_formula(node)) {
        const CellAddress at{node.row, node.col};
        if (out[node.sheet_id].cycle.count(at) == 0U && out[node.sheet_id].volatile_chain.count(at) == 0U) {
          out[node.sheet_id].stale.insert(at);
        }
      }
    }
  }
  return out;
}

bool Workbook::saves_stale_formulas() const {
  if (calc_mode_ == CalcMode::kAuto) {
    return false;
  }
  if (host_tokens_->has_posts()) {
    return true;
  }
  for (const eval::CellNodeId& node : engine_->stale_cells()) {
    const Cell* cell = node.sheet_id < sheets_.size() ? sheets_[node.sheet_id].cell_at(node.row, node.col) : nullptr;
    if (cell != nullptr && !cell->formula_text.empty()) {
      return true;
    }
  }
  return false;
}

Expected<void, Error> Workbook::set_cell_xf_index(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                                  std::uint32_t xf_index) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheets_.size(), row, col));
  // A style write can grow the sheet's sparse row store, so serialize it
  // with recalc just like all other workbook-level cell mutations. The
  // sheet-level setter deliberately bypasses literal-write spill invalidation
  // so formatting a live spill phantom preserves the dynamic array.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  set_cell_xf_index_locked(sheet_index, row, col, xf_index);
  return Expected<void, Error>::Ok();
}

void Workbook::set_cell_xf_index_locked(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                        std::uint32_t xf_index) {
  sheets_[sheet_index].set_cell_xf_index(row, col, xf_index);
}

Expected<void, Error> Workbook::clear_cell_xf_index(std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheets_.size(), row, col));
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  sheets_[sheet_index].clear_cell_xf_index(row, col);
  return Expected<void, Error>::Ok();
}

namespace {

Expected<void, Error> check_style_rect(std::size_t sheet_index, std::size_t sheet_count, const StyleRect& rect) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheet_count, rect.last_row, rect.last_col));
  if (rect.first_row > rect.last_row || rect.first_col > rect.last_col) {
    return make_error(FormulonErrorCode::kInvalidArgument, "range is inverted");
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<std::vector<std::uint32_t>, Error> Workbook::range_style_bases(std::size_t sheet_index, const StyleRect& rect,
                                                                        std::vector<StyleCell> excluded) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::range_style_bases(sheets_[sheet_index], rect, std::move(excluded));
}

Expected<std::size_t, Error> Workbook::count_cell_xf_indices(std::size_t sheet_index, const StyleRect& rect) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::count_cell_xf_indices(sheets_[sheet_index], rect);
}

Expected<std::size_t, Error> Workbook::copy_cell_xf_indices(std::size_t sheet_index, const StyleRect& rect,
                                                            StyleCellXf* out, std::size_t capacity) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::copy_cell_xf_indices(sheets_[sheet_index], rect, out, capacity);
}

Expected<std::vector<StyleCell>, Error> Workbook::show_phonetic_cells(std::size_t sheet_index,
                                                                      const StyleRect& rect) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::show_phonetic_cells(sheets_[sheet_index], rect);
}

Expected<void, Error> Workbook::remap_range_style(std::size_t sheet_index, const StyleRect& rect,
                                                  std::vector<XfRemap> map) {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  sort_by_index(map, [](const XfRemap& lhs, const XfRemap& rhs) { return lhs.from < rhs.from; });
  for (std::size_t i = 0; i < map.size(); ++i) {
    if (map[i].to >= styles_.cell_xfs.size()) {
      return make_error(FormulonErrorCode::kIndexOutOfRange, "to_xf out of range",
                        "to_xf=" + std::to_string(map[i].to) + " count=" + std::to_string(styles_.cell_xfs.size()));
    }
    if (i > 0U && map[i - 1U].from == map[i].from) {
      return make_error(FormulonErrorCode::kInvalidArgument, "pairs holds a repeated from_xf",
                        "from_xf=" + std::to_string(map[i].from));
    }
  }
  XfMap table;
  table.pairs = map.data();
  table.count = map.size();
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return formulon::remap_range_style(sheets_[sheet_index], rect, table);
}

Expected<void, Error> Workbook::set_range_xf_index(std::size_t sheet_index, const StyleRect& rect,
                                                   std::uint32_t xf_index) {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  if (xf_index >= styles_.cell_xfs.size()) {
    return make_error(FormulonErrorCode::kIndexOutOfRange, "xf_index out of range",
                      "xf_index=" + std::to_string(xf_index) + " count=" + std::to_string(styles_.cell_xfs.size()));
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return formulon::set_range_xf_index(sheets_[sheet_index], rect, xf_index);
}

Expected<std::vector<std::uint8_t>, Error> Workbook::snapshot_range_style(std::size_t sheet_index,
                                                                          const StyleRect& rect) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::snapshot_range_style(sheets_[sheet_index], rect);
}

Expected<void, Error> Workbook::restore_range_style(std::size_t sheet_index, const std::uint8_t* bytes,
                                                    std::size_t len) {
  if (sheet_index >= sheets_.size()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "sheet_index out of range");
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return formulon::restore_range_style(sheets_[sheet_index], bytes, len, styles_.cell_xfs.size());
}

namespace {

Error sheet_out_of_range(std::size_t sheet, std::size_t count) {
  return make_error(FormulonErrorCode::kSheetIndexOutOfRange, "sheet index out of range",
                    "sheet=" + std::to_string(sheet) + " sheet_count=" + std::to_string(count));
}

// `id`'s value, assigning the next session id first when it has none.
std::uint32_t assigned(const Workbook& wb, RuntimeId& id) {
  if (id.value() == 0U) {
    id.assign(wb.allocate_runtime_id());
  }
  return id.value();
}

}  // namespace

std::uint32_t Workbook::validation_runtime_id(std::size_t sheet, std::size_t index) const {
  return assigned(*this, sheets_[sheet].validations()[index].runtime_id);
}

std::uint32_t Workbook::cf_rule_runtime_id(std::size_t sheet, std::size_t block, std::size_t rule) const {
  return assigned(*this, sheets_[sheet].conditional_formats()[block].rules[rule].runtime_id);
}

std::optional<std::size_t> Workbook::find_validation(std::size_t sheet, std::uint32_t id) const noexcept {
  if (sheet >= sheets_.size() || id == 0U) {
    return std::nullopt;
  }
  const std::vector<DataValidation>& validations = sheets_[sheet].validations();
  for (std::size_t i = 0; i < validations.size(); ++i) {
    if (validations[i].runtime_id.value() == id) {
      return i;
    }
  }
  return std::nullopt;
}

Expected<std::uint32_t, Error> Workbook::add_validation(std::size_t sheet, DataValidation validation) {
  if (sheet >= sheets_.size()) {
    return sheet_out_of_range(sheet, sheets_.size());
  }
  validation.runtime_id.assign(allocate_runtime_id());
  std::vector<DataValidation>& validations = sheets_[sheet].mutable_validations();
  validations.push_back(std::move(validation));
  return validations.back().runtime_id.value();
}

Expected<void, Error> Workbook::remove_validation(std::size_t sheet, std::uint32_t id) {
  if (sheet >= sheets_.size()) {
    return sheet_out_of_range(sheet, sheets_.size());
  }
  const std::optional<std::size_t> index = find_validation(sheet, id);
  if (!index.has_value()) {
    return make_error(FormulonErrorCode::kNotFound, "id does not name a validation", "id=" + std::to_string(id));
  }
  std::vector<DataValidation>& validations = sheets_[sheet].mutable_validations();
  validations.erase(validations.begin() + static_cast<std::ptrdiff_t>(*index));
  return Expected<void, Error>::Ok();
}

std::uint32_t Workbook::sparkline_group_runtime_id(std::size_t sheet, std::size_t index) const {
  std::vector<RuntimeId>& ids = sheets_[sheet].sparkline_group_ids();
  if (index >= ids.size()) {
    ids.resize(index + 1U);
  }
  return assigned(*this, ids[index]);
}

std::optional<std::size_t> Workbook::find_sparkline_group(std::size_t sheet, std::uint32_t id) const {
  if (sheet >= sheets_.size() || id == 0U) {
    return std::nullopt;
  }
  const std::vector<RuntimeId>& ids = sheets_[sheet].sparkline_group_ids();
  const std::size_t count = io::sheet_sparkline_groups(sheets_[sheet]).size();
  for (std::size_t i = 0; i < ids.size() && i < count; ++i) {
    if (ids[i].value() == id) {
      return i;
    }
  }
  return std::nullopt;
}

}  // namespace formulon
