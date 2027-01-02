#include "workbook_ref_rewrite.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/builtin_names.h"
#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "io/ext_lst_refs.h"
#include "io/worksheet_child_refs.h"
#include "io/xlsb/tail_refs.h"
#include "io/xml_utils.h"
#include "io/xsd_int.h"
#include "parser/ast.h"
#include "parser/ast_shift.h"
#include "pivot/pivot_cache.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "table.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"

namespace formulon {

namespace {
// Parses the book-views fragment losslessly: comments, PIs and whitespace text kept.
constexpr unsigned int kBookViewsParseFlags =
    pugi::parse_default | pugi::parse_comments | pugi::parse_pi | pugi::parse_ws_pcdata;
}  // namespace

bool remap_book_views_xml(std::string& book_views_xml, const std::vector<std::uint32_t>& old_to_new) {
  if (book_views_xml.empty() || old_to_new.empty()) {
    return false;
  }

  pugi::xml_document document;
  const pugi::xml_parse_result parsed =
      document.load_buffer(book_views_xml.data(), book_views_xml.size(), kBookViewsParseFlags, pugi::encoding_utf8);
  if (!parsed) {
    return false;
  }
  const pugi::xml_node root = document.document_element();
  if (!root || std::string_view(root.name()) != "bookViews") {
    return false;
  }

  const std::uint32_t default_new_index = old_to_new.front();
  bool changed = false;
  const auto remap_attribute = [&](pugi::xml_node view, const char* name) {
    pugi::xml_attribute attribute = view.attribute(name);
    if (!attribute) {
      if (default_new_index == 0U) {
        return;
      }
      view.append_attribute(name).set_value(default_new_index);
      changed = true;
      return;
    }

    std::uint32_t old_index = 0;
    if (!io::parse_xsd_nonneg_int(attribute.value(), &old_index)) {
      return;
    }
    const std::uint32_t new_index = old_index < old_to_new.size() ? old_to_new[old_index] : default_new_index;
    if (new_index == old_index) {
      return;
    }
    attribute.set_value(new_index);
    changed = true;
  };

  for (pugi::xml_node view = root.child("workbookView"); view; view = view.next_sibling("workbookView")) {
    remap_attribute(view, "activeTab");
    remap_attribute(view, "firstSheet");
  }
  if (!changed) {
    return false;
  }

  book_views_xml = io::kept_xml(root, book_views_xml);
  return true;
}

namespace {

constexpr pugi::xml_parse_status kNoParseError = pugi::status_ok;

pugi::xml_node first_workbook_view(const pugi::xml_document& document) {
  const pugi::xml_node root = document.document_element();
  if (!root || std::string_view(root.name()) != "bookViews") {
    return pugi::xml_node();
  }
  return root.child("workbookView");
}

// The order an x14 conditional format with no linked legacy format takes from its own rules. Formula-threshold icon
// sets take the value order as measured for a cross-sheet threshold under inserts and deletes on both axes; one
// measured delete keeps the pre-edit order instead (RawX14FormulaIconSetDeleteOrderGap). The rest stay in place.
SqrefOrder UnlinkedX14CfSqrefOrder(const std::vector<io::X14CfRuleRef>& rules) {
  const bool formula_icon_sets =
      !rules.empty() && std::all_of(rules.begin(), rules.end(), [](const io::X14CfRuleRef& rule) {
        return rule.rule_class == io::X14CfRuleClass::kFormulaIconSet;
      });
  return formula_icon_sets ? SqrefOrder::kValueRule : SqrefOrder::kInPlace;
}

}  // namespace

bool rewrite_formula_in_place(std::string& text, const parser::RefTransform& transform) {
  FormulaRewriteResult result = rewrite_formula(text, transform);
  if (!result.changed) {
    return false;
  }
  text = std::move(result.text);
  return true;
}

bool rewrite_name_body_in_place(std::string& text, const parser::RefTransform& transform) {
  FormulaRewriteResult result = rewrite_name_body(text, transform);
  if (!result.changed) {
    return false;
  }
  text = std::move(result.text);
  return true;
}

namespace {

// Appends the rewrite of the formula cell `cell` at `(row, col)` to `updates` when `transform` changes it.
void collect_rewritten_cell(std::uint32_t row, std::uint32_t col, const Cell& cell,
                            const parser::RefTransform& transform, std::vector<FormulaCellUpdate>& updates) {
  if (cell.formula_text.empty() ||
      (transform.filters_parsed_trees() && cell.tree != nullptr && !transform.may_rewrite(cell.tree->root()))) {
    return;
  }
  FormulaRewriteResult result = rewrite_formula(cell.formula_text, transform);
  if (result.changed) {
    updates.push_back(FormulaCellUpdate{row, col, std::move(result.text)});
  }
}

std::vector<FormulaCellUpdate> rewritten_formula_cells_by_scan(const Sheet& sheet,
                                                               const parser::RefTransform& transform) {
  std::vector<FormulaCellUpdate> updates;
  for (const auto& [row, cells] : sheet.rows()) {
    for (const auto& [col, cell] : cells) {
      collect_rewritten_cell(row, static_cast<std::uint32_t>(col), cell, transform, updates);
    }
  }
  return updates;
}

}  // namespace

std::optional<std::string> rewritten_formula(std::string_view text, const parser::RefTransform& transform) {
  FormulaRewriteResult result = rewrite_formula(text, transform);
  return result.changed ? std::optional<std::string>(std::move(result.text)) : std::nullopt;
}

std::vector<FormulaCellUpdate> rewritten_formula_cells(Sheet& sheet, const parser::RefTransform& transform) {
  const std::vector<std::string>* names =
      transform.filters_parsed_trees() ? transform.required_name_references() : nullptr;
  if (names == nullptr) {
    return rewritten_formula_cells_by_scan(sheet, transform);
  }
  // Only a cell that mentions a required spelling can change, or one that does not parse and so only the text
  // rewrite reads.
  std::vector<FormulaCellUpdate> updates;
  for (const auto& [row, col] : formula_cells_maybe_referencing(sheet, *names, true)) {
    if (const Cell* cell = sheet.cell_at(row, col); cell != nullptr) {
      collect_rewritten_cell(row, col, *cell, transform, updates);
    }
  }
#ifndef NDEBUG
  if (sheet.formula_cell_count() <= kScanCheckEntries) {
    std::vector<FormulaCellUpdate> scanned = rewritten_formula_cells_by_scan(sheet, transform);
    sort_by_index(scanned, [](const FormulaCellUpdate& lhs, const FormulaCellUpdate& rhs) {
      return lhs.row != rhs.row ? lhs.row < rhs.row : lhs.col < rhs.col;
    });
    assert(scanned.size() == updates.size() &&
           std::equal(scanned.begin(), scanned.end(), updates.begin(),
                      [](const FormulaCellUpdate& lhs, const FormulaCellUpdate& rhs) {
                        return lhs.row == rhs.row && lhs.col == rhs.col && lhs.formula == rhs.formula;
                      }) &&
           "the rename walk over the mention index differs from the full scan");
  }
#endif
  return updates;
}

std::vector<std::string_view> sheet_name_views(const std::vector<Sheet>& sheets) {
  std::vector<std::string_view> names;
  names.reserve(sheets.size());
  for (const Sheet& sheet : sheets) {
    names.push_back(sheet.name());
  }
  return names;
}

std::uint32_t book_views_active_tab(const std::string& book_views_xml) {
  pugi::xml_document document;
  if (book_views_xml.empty() ||
      document.load_buffer(book_views_xml.data(), book_views_xml.size(), pugi::parse_default, pugi::encoding_utf8)
              .status != kNoParseError) {
    return 0U;
  }
  std::uint32_t index = 0;
  if (!io::parse_xsd_nonneg_int(first_workbook_view(document).attribute("activeTab").value(), &index)) {
    return 0U;
  }
  return index;
}

std::vector<std::uint32_t> further_windows_past_last_sheet(const std::string& book_views_xml, std::size_t sheet_count) {
  std::vector<std::uint32_t> windows;
  pugi::xml_document document;
  if (book_views_xml.empty() ||
      document.load_buffer(book_views_xml.data(), book_views_xml.size(), pugi::parse_default, pugi::encoding_utf8)
              .status != kNoParseError) {
    return windows;
  }
  std::uint32_t window = 0;
  for (pugi::xml_node view = first_workbook_view(document); view; view = view.next_sibling("workbookView"), ++window) {
    if (window != 0U && io::attr_u32(view, "activeTab") >= sheet_count) {
      windows.push_back(window);
    }
  }
  return windows;
}

void deselect_in_windows(std::string& extra_views_xml, const std::vector<std::uint32_t>& windows) {
  pugi::xml_document document;
  if (extra_views_xml.empty() || document.load_buffer(extra_views_xml.data(), extra_views_xml.size(),
                                                      pugi::parse_default | pugi::parse_fragment, pugi::encoding_utf8)
                                         .status != kNoParseError) {
    return;
  }
  bool changed = false;
  std::string rebuilt;
  for (pugi::xml_node view : document.children("sheetView")) {
    const std::uint32_t window = io::attr_u32(view, "workbookViewId");
    if (std::find(windows.begin(), windows.end(), window) != windows.end()) {
      changed = view.remove_attribute("tabSelected") || changed;
    }
    io::append_raw_xml(rebuilt, view);
  }
  if (changed) {
    extra_views_xml = std::move(rebuilt);
  }
}

bool set_book_views_active_tab(std::string& book_views_xml, std::uint32_t index) {
  pugi::xml_document document;
  pugi::xml_node view;
  if (!book_views_xml.empty() &&
      document.load_buffer(book_views_xml.data(), book_views_xml.size(), kBookViewsParseFlags, pugi::encoding_utf8)
              .status == kNoParseError) {
    view = first_workbook_view(document);
  }
  if (!view) {
    if (!io::check_xml_memory()) {
      return false;
    }
    book_views_xml = "<bookViews><workbookView activeTab=\"" + std::to_string(index) + "\"/></bookViews>";
    return true;
  }
  pugi::xml_attribute active = view.attribute("activeTab");
  (active ? active : view.append_attribute("activeTab")).set_value(index);
  std::uint32_t first = 0;
  if (pugi::xml_attribute first_attr = view.attribute("firstSheet");
      first_attr && io::parse_xsd_nonneg_int(first_attr.value(), &first) && first > index) {
    first_attr.set_value(index);
  }
  book_views_xml = io::kept_xml(document.document_element(), book_views_xml);
  return io::check_xml_memory().has_value();
}

void rewrite_sheet_metadata_formulas(Workbook& owner, std::vector<Sheet>& sheets,
                                     const std::vector<const parser::RefTransform*>& per_sheet,
                                     std::vector<TableMetadata>& tables,
                                     std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                                     std::string_view direct_sheet_old, std::string_view direct_sheet_new,
                                     std::string_view removed_sheet_name, const parser::RefTransform& unowned_transform,
                                     std::optional<std::size_t> skip_rules_on) {
  assert(per_sheet.size() == sheets.size());
  if (per_sheet.empty()) {
    return;
  }
  // Every edit that rewrites stored references passes here; a verbatim part from the load may now name the wrong cells.
  owner.bump_reference_epoch();

  const auto transform_for = [&per_sheet](std::size_t i) -> const parser::RefTransform& { return *per_sheet[i]; };

  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    Sheet& sheet = sheets[sheet_idx];
    const parser::RefTransform& transform = transform_for(sheet_idx);
    // The caller regroups the rules of the sheet at `skip_rules_on` itself.
    if (skip_rules_on != sheet_idx) {
      for (cf::ConditionalFormat& conditional_format : sheet.mutable_conditional_formats()) {
        for (cf::CFRule& rule : conditional_format.rules) {
          cf::for_each_rule_formula(rule,
                                    [&transform](std::string& text) { rewrite_formula_in_place(text, transform); });
        }
      }

      // Internal hyperlink locations are left alone: Excel keeps their text through every edit and rename.
      for (DataValidation& validation : sheet.mutable_validations()) {
        rewrite_formula_in_place(validation.formula1, transform);
        rewrite_formula_in_place(validation.formula2, transform);
      }

      // Formulas inside retained extensions: sparkline sources, x14 rule and
      // validation formulas.
      std::string ext_lst = sheet.ext_lst_xml();
      const auto remap = [&transform](std::string_view text) { return rewritten_formula(text, transform); };
      if (io::remap_ext_lst_formulas(ext_lst, remap)) {
        sheet.set_ext_lst_xml(std::move(ext_lst));
      }
    }
    if (!sheet.xlsb_tail().empty()) {
      XlsbSheetTail tail = sheet.xlsb_tail();
      // Such a caller moves cells out of ranges that stay, so a kept rule follows its anchor cell.
      io::xlsb::remap_tail_formulas(tail, transform, /*anchor_moves=*/skip_rules_on == sheet_idx);
      sheet.set_xlsb_tail(std::move(tail));
    }
  }

  for (TableMetadata& table : tables) {
    const parser::RefTransform& transform =
        table.sheet_index < sheets.size() ? transform_for(table.sheet_index) : unowned_transform;
    rewrite_formula_in_place(table.ref, transform);
    for (TableColumn& column : table.columns) {
      rewrite_formula_in_place(column.calculated_column_formula, transform);
      rewrite_formula_in_place(column.totals_row_formula, transform);
    }
  }

  for (std::unique_ptr<pivot::PivotCache>& cache : pivot_caches) {
    // A deleted sheet leaves every cache source as written; its refresh then fails.
    if (cache == nullptr || !removed_sheet_name.empty()) {
      continue;
    }
    // The records stay what the source gave them; Excel moves only the reference.
    const bool from_source = cache->records_from_source();
    pivot::WorksheetSource& source = cache->mutable_worksheet_source();
    if (!direct_sheet_old.empty() &&
        detail::find_sheet_index(sheets, source.sheet) == detail::find_sheet_index(sheets, direct_sheet_old)) {
      source.sheet.assign(direct_sheet_new);
    }
    const std::size_t owner_sheet = detail::find_sheet_index(sheets, source.sheet);
    const parser::RefTransform& transform =
        owner_sheet != Workbook::kNoSheet ? transform_for(owner_sheet) : unowned_transform;
    rewrite_formula_in_place(source.ref, transform);
    if (from_source) {
      cache->mark_records_from_source();
    }
  }
}

bool rewrite_workbook_references(Workbook& owner, std::vector<Sheet>& sheets, DefinedNameTable& defined_names,
                                 std::vector<TableMetadata>& tables,
                                 std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                                 const parser::RefTransform& transform,
                                 const eval::RecalcEngine::LockedMutator& mutator, const FormulaTree::Ledger& ledger,
                                 std::string_view direct_sheet_old, std::string_view direct_sheet_new,
                                 std::string_view removed_sheet_name, FormulaRebind rebind) {
  // A sheet mutation applies the same policy everywhere, so every slot of the
  // per-sheet table points at the single transform the caller supplied.
  const std::vector<const parser::RefTransform*> uniform(sheets.size(), &transform);
  return rewrite_workbook_formulas(owner, sheets, defined_names, tables, pivot_caches, uniform, transform, mutator,
                                   ledger, direct_sheet_old, direct_sheet_new, removed_sheet_name, rebind);
}

bool rewrite_workbook_formulas(Workbook& owner, std::vector<Sheet>& sheets, DefinedNameTable& defined_names,
                               std::vector<TableMetadata>& tables,
                               std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                               const std::vector<const parser::RefTransform*>& per_sheet,
                               const parser::RefTransform& unowned_transform,
                               const eval::RecalcEngine::LockedMutator& mutator, const FormulaTree::Ledger& ledger,
                               std::string_view direct_sheet_old, std::string_view direct_sheet_new,
                               std::string_view removed_sheet_name, FormulaRebind rebind) {
  std::vector<std::vector<FormulaCellUpdate>> cell_updates(sheets.size());

  // Collect first so replacing a formula cannot invalidate the row/cell
  // references used by the scan. The cell store's physical coordinates do
  // not move during a sheet rename/removal transform.
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    cell_updates[sheet_idx] = rewritten_formula_cells(sheets[sheet_idx], *per_sheet[sheet_idx]);
  }
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    for (FormulaCellUpdate& update : cell_updates[sheet_idx]) {
      rewrite_cell_formula_text(sheets[sheet_idx], update.row, update.col, std::move(update.formula), ledger);
      // Rebinding dirties changed formulas and the FORMULATEXT / ISFORMULA readers observing them; a
      // spelling-only change keeps its edges and leaves those readers as they were until the next calculation.
      if (rebind == FormulaRebind::kRebind) {
        const eval::CellNodeId node = make_node(sheet_idx, update.row, update.col);
        mutator.mark_dirty(node);
        mutator.mark_observers_dirty(node, sheets[sheet_idx]);
      }
    }
  }

  const bool defined_names_changed = rewrite_defined_names(defined_names, per_sheet, unowned_transform);
  rewrite_sheet_metadata_formulas(owner, sheets, per_sheet, tables, pivot_caches, direct_sheet_old, direct_sheet_new,
                                  removed_sheet_name, unowned_transform);
  return defined_names_changed;
}

bool rewrite_defined_names(DefinedNameTable& names, const std::vector<const parser::RefTransform*>& per_sheet,
                           const parser::RefTransform& unowned_transform) {
  const auto transform_of = [&](const DefinedName& entry) {
    if (entry.local_sheet_id >= 0) {
      const std::size_t owner = static_cast<std::size_t>(entry.local_sheet_id);
      if (owner < per_sheet.size()) {
        assert(per_sheet[owner] != nullptr);
        return per_sheet[owner];
      }
    }
    return &unowned_transform;
  };
  // The cached parsed bodies pick the candidates; writing a body frees them, so the writes follow the walk.
  std::vector<std::size_t> candidates;
  {
    const DefinedNameTable::BodyReadScope reading(names);
    // When every transform rewrites only trees naming some spelling, the table's mention map narrows the walk.
    std::vector<std::string> required;
    bool narrowed = true;
    const auto require = [&](const parser::RefTransform* transform) {
      if (transform == nullptr) {
        return;
      }
      const std::vector<std::string>* spellings =
          transform->filters_parsed_trees() ? transform->required_name_references() : nullptr;
      if (spellings == nullptr) {
        narrowed = false;
        return;
      }
      required.insert(required.end(), spellings->begin(), spellings->end());
    };
    for (const parser::RefTransform* transform : per_sheet) {
      require(transform);
    }
    require(&unowned_transform);
    const auto accepts = [&](std::size_t i) {
      const DefinedName& entry = names.entries()[i];
      const parser::RefTransform& transform = *transform_of(entry);
      if (!transform.filters_parsed_trees()) {
        return true;
      }
      const parser::AstNode* root = names.parsed_body(entry, &eval::parse_name_body);
      return root == nullptr || transform.may_rewrite(*root);
    };
    std::vector<std::size_t> every;
    if (!narrowed) {
      every.resize(names.size());
      for (std::size_t i = 0; i < every.size(); ++i) {
        every[i] = i;
      }
    }
    for (const std::size_t i : narrowed ? defined_names_maybe_referencing(names, required) : every) {
      if (accepts(i)) {
        candidates.push_back(i);
      }
    }
#ifndef NDEBUG
    if (names.size() <= kScanCheckEntries) {
      std::vector<std::size_t> expected;
      for (std::size_t i = 0; i < names.size(); ++i) {
        if (accepts(i)) {
          expected.push_back(i);
        }
      }
      assert(candidates == expected);
    }
#endif
  }
  bool any_changed = false;
  for (const std::size_t i : candidates) {
    any_changed |= rewrite_name_body_in_place(names.formula(i), *transform_of(names.entries()[i]));
  }
  return any_changed;
}

void shift_retained_extension_ranges(Sheet& sheet, const StructuralEdit& edit) {
  const auto remap = [&edit](std::vector<MergeRange>& ranges) {
    shift_sqref_ranges(ranges, edit, SqrefOrder::kInPlace);
  };
  // An x14 conditional format follows the order of the legacy format its rule ids link to;
  // an unlinked one takes the order of its own rules.
  const auto cf_remap = [&edit, &sheet](std::vector<MergeRange>& ranges, const std::vector<io::X14CfRuleRef>& rules) {
    SqrefOrder order = UnlinkedX14CfSqrefOrder(rules);
    bool far_edge_whole = !rules.empty() && std::none_of(rules.begin(), rules.end(), [](const io::X14CfRuleRef& rule) {
      return rule.far_edge_splits;
    });
    for (const cf::ConditionalFormat& format : sheet.conditional_formats()) {
      const bool linked = std::any_of(format.rules.begin(), format.rules.end(), [&rules](const cf::CFRule& rule) {
        return !rule.id.empty() && std::any_of(rules.begin(), rules.end(), [&rule](const io::X14CfRuleRef& x14) {
          return !x14.id.empty() && strings::case_insensitive_eq(rule.id, x14.id);
        });
      });
      if (linked) {
        order = cf_sqref_order(format, sheet.name());
        far_edge_whole = !format.rules.empty() &&
                         std::none_of(format.rules.begin(), format.rules.end(), cf::far_edge_edit_splits_rule);
        break;
      }
    }
    shift_cf_sqref_ranges(ranges, edit, order, far_edge_whole);
  };
  const auto dv_remap = [&edit](std::vector<MergeRange>& ranges) { shift_validation_sqref_ranges(ranges, edit); };
  // A row/column insert gives the new band a copy of each sparkline hosted next to it.
  const bool clones = !edit.band.has_value() && !edit.is_delete && edit.index > 0U;
  const io::SparklineClone clone{edit.row_axis, edit.index - 1U, edit.count};
  std::string ext_lst = sheet.ext_lst_xml();
  std::vector<std::size_t> removed_groups;
  if (io::remap_ext_lst_sqrefs(ext_lst, remap, clones ? &clone : nullptr, rewritten_formula, &removed_groups, cf_remap,
                               dv_remap)) {
    sheet.set_ext_lst_xml(std::move(ext_lst));
  }
  // A dropped group takes its session id along; the ids of the groups after it stay theirs.
  std::vector<RuntimeId>& group_ids = sheet.sparkline_group_ids();
  for (const std::size_t position : removed_groups) {
    if (position < group_ids.size()) {
      group_ids.erase(group_ids.begin() + static_cast<std::ptrdiff_t>(position));
    }
  }
  io::remap_worksheet_children(sheet.mutable_raw_extensions(), edit);
  if (!sheet.xlsb_tail().empty()) {
    XlsbSheetTail tail = sheet.xlsb_tail();
    const auto cf_block_remap = [&edit, &sheet](std::vector<MergeRange>& ranges, cf::ConditionalFormat format) {
      format.sqref = cf::sqref_of(ranges);
      ranges = cf_sqref_after_edit(format, edit, sheet.name());
    };
    io::xlsb::remap_tail_sqrefs(tail, remap, cf_remap, cf_block_remap, dv_remap);
    io::xlsb::remap_tail_child_refs(tail, edit);
    if (clones) {
      io::xlsb::clone_tail_sparklines(tail, clone);
    }
    sheet.set_xlsb_tail(std::move(tail));
  }
}

}  // namespace formulon
