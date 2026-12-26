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
#include "eval/pivot_formula.h"
#include "eval/recalc_engine.h"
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
#include "sheet.h"
#include "sheet_name.h"
#include "styles.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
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

// True when `node` addresses an existing cell that holds a formula.
bool holds_formula(const std::vector<Sheet>& sheets, const eval::CellNodeId& node) {
  const Cell* cell = node.sheet_id < sheets.size() ? sheets[node.sheet_id].cell_at(node.row, node.col) : nullptr;
  return cell != nullptr && !cell->formula_text.empty();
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
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  Arena parser_arena;
  for (std::size_t index = 0; index < sheets_.size(); ++index) {
    Sheet& sheet = sheets_[index];
    for (const CellAddress address : sheet.all_formula_cells()) {
      const Cell* cell = sheet.cell_at(address.row, address.col);
      if (cell == nullptr) {
        continue;
      }
      std::string text = eval::spell_loaded_cell_formula(*this, index, locale, folds, cell->formula_text);
      if (text == cell->formula_text) {
        continue;
      }
      rewrite_cell_formula_text(sheet, address.row, address.col, std::move(text), kept_tree_bytes_);
      // The respelling binds a name the file's spelling reached only through the load's renames, so the cell
      // registers again under what it now reads.
      parser_arena.reset();
      if (const parser::AstNode* root = cell_formula_root(*sheet.cell_at(address.row, address.col), parser_arena)) {
        mutator.register_formula(make_node(index, address.row, address.col), *root, *this);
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
  const auto is_formula = [&](const eval::CellNodeId& node) { return holds_formula(sheets_, node); };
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
    if (holds_formula(sheets_, node)) {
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
