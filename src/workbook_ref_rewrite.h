//
// Rewrites every formula-bearing holder in a workbook through one
// `parser::RefTransform`: cell formulas, defined names, and the sheet-attached
// and workbook-level metadata that carries a formula or a sheet reference.
// Shared by the sheet rename / remove and row / column edit paths of
// `Workbook`.

#ifndef FORMULON_WORKBOOK_REF_REWRITE_H_
#define FORMULON_WORKBOOK_REF_REWRITE_H_

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/recalc_engine.h"
#include "formula_tree.h"
#include "io/ext_lst_refs.h"
#include "parser/ast_shift.h"
#include "pivot/pivot_cache.h"
#include "sheet.h"
#include "table.h"

namespace formulon {

class Workbook;

/// Whether a rewritten cell formula needs its dependencies rebuilt.
enum class FormulaRebind : std::uint8_t {
  kRebind,
  kRespell,
};

using parser::FormulaRewriteResult;
using parser::rewrite_formula;

/// Rewrites `text` under `transform`. Returns whether it changed; `text` is
/// left untouched otherwise.
bool rewrite_formula_in_place(std::string& text, const parser::RefTransform& transform);
// `rewrite_formula_in_place` for a defined-name body.
bool rewrite_name_body_in_place(std::string& text, const parser::RefTransform& transform);

/// A formula cell whose text changes under a transform.
struct FormulaCellUpdate {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::string formula;
};

/// The text of `text` rewritten under `transform`, or nothing when it leaves the text unchanged.
std::optional<std::string> rewritten_formula(std::string_view text, const parser::RefTransform& transform);

/// The formula cells of `sheet` that `transform` rewrites, with their rewritten text: in (row, col) order for a
/// transform that names the defined-name spellings it requires (`required_name_references`), else in the cell
/// store's order. Nothing is written to the sheet.
std::vector<FormulaCellUpdate> rewritten_formula_cells(Sheet& sheet, const parser::RefTransform& transform);

/// The names of `sheets` in order, as views into the sheets.
std::vector<std::string_view> sheet_name_views(const std::vector<Sheet>& sheets);

// Applies a per-sheet AST transform to every non-cell formula holder:
// conditional-format rules and their formula thresholds, data validations,
// table refs and calculated columns, and pivot-cache worksheet sources.
// Internal hyperlink locations are not among them: Excel keeps their text.
//
// `per_sheet[i]` governs the metadata owned by `sheets[i]`. A row/column edit
// needs `local_means_target` enabled only on the edited sheet — an unqualified
// reference on any other sheet names that other sheet and must be left alone —
// while a rename or removal passes the same transform in every slot.
//
// Tables and pivot caches hang off the workbook rather than off a `Sheet`, so
// each resolves its own owner: a table through its `sheet_index`, a cache
// through the sheet name recorded in its worksheet source. An owner that does
// not resolve uses `unowned_transform` instead of borrowing slot zero. This is
// important for a row/column edit: an unqualified reference on a missing
// worksheet must not be treated as local to the first sheet.
//
// `direct_sheet_old/new` covers OOXML's worksheetSource/@sheet field, which is
// a plain metadata string rather than a formula AST. For removal, a pivot
// cache source is left exactly as written, as Excel keeps it.
//
// Every edit that rewrites stored references reaches this function, which
// bumps `owner`'s reference epoch; `sheets`, `tables` and `pivot_caches` are
// `owner`'s own.
//
// `per_sheet` holds one non-null slot per sheet. On the sheet at
// `skip_rules_on` the conditional-format rule formulas, the validation
// formulas and the formulas of the retained `<extLst>` are left to the caller.
void rewrite_sheet_metadata_formulas(Workbook& owner, std::vector<Sheet>& sheets,
                                     const std::vector<const parser::RefTransform*>& per_sheet,
                                     std::vector<TableMetadata>& tables,
                                     std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                                     std::string_view direct_sheet_old, std::string_view direct_sheet_new,
                                     std::string_view removed_sheet_name, const parser::RefTransform& unowned_transform,
                                     std::optional<std::size_t> skip_rules_on = std::nullopt);

// Applies one AST transform to every formula-bearing holder in the workbook.
// The caller supplies the transform policy, so rename and removal share the
// exact same parse/identity/error behaviour. `direct_sheet_old/new` covers
// OOXML's worksheetSource/@sheet field, which is a plain metadata string
// rather than a formula AST. For removal, `removed_sheet_name` leaves pivot
// cache sources as written.
//
// Precondition: caller holds the engine mutex. Formula writes go to the
// `Sheet` directly (`rewrite_cell_formula_text`, keeping each rewritten
// cell's parse against `ledger`) and never route through the public Workbook
// setter (which would attempt to acquire this mutex again).
//
// Structural sheet mutations use this one path for cells and every
// formula-bearing metadata holder, so string literals, unresolved names, and
// external references do not accidentally participate in a sheet mutation.
// Returns whether any defined name changed.
bool rewrite_workbook_references(Workbook& owner, std::vector<Sheet>& sheets, DefinedNameTable& defined_names,
                                 std::vector<TableMetadata>& tables,
                                 std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                                 const parser::RefTransform& transform,
                                 const eval::RecalcEngine::LockedMutator& mutator, const FormulaTree::Ledger& ledger,
                                 std::string_view direct_sheet_old, std::string_view direct_sheet_new,
                                 std::string_view removed_sheet_name, FormulaRebind rebind = FormulaRebind::kRebind);

/// `rewrite_workbook_references` with one transform per sheet: `per_sheet[i]` governs the cells and the
/// metadata owned by `sheets[i]` and the names local to it, `unowned_transform` the workbook-scope names and
/// the holders with no owning sheet. `per_sheet` has one slot per sheet.
bool rewrite_workbook_formulas(Workbook& owner, std::vector<Sheet>& sheets, DefinedNameTable& defined_names,
                               std::vector<TableMetadata>& tables,
                               std::vector<std::unique_ptr<pivot::PivotCache>>& pivot_caches,
                               const std::vector<const parser::RefTransform*>& per_sheet,
                               const parser::RefTransform& unowned_transform,
                               const eval::RecalcEngine::LockedMutator& mutator, const FormulaTree::Ledger& ledger,
                               std::string_view direct_sheet_old, std::string_view direct_sheet_new,
                               std::string_view removed_sheet_name, FormulaRebind rebind);

/// Remaps the `<workbookView>` `activeTab` / `firstSheet` indices in the raw
/// `<bookViews>` fragment. Each entry in `old_to_new` maps one pre-mutation
/// sheet index to its post-mutation index. Missing index attributes use the
/// OOXML default of zero and are materialized only when that default changes.
/// An index past the last sheet stands for the first one, as Excel opens it.
/// Attributes that are no index, malformed fragments, wrong roots, and
/// fragments that need no change remain byte-identical.
bool remap_book_views_xml(std::string& book_views_xml, const std::vector<std::uint32_t>& old_to_new);

/// Reads the first `<workbookView>`'s `activeTab` from the raw `<bookViews>`
/// fragment. An empty or malformed fragment, a missing element or attribute,
/// and a value outside the non-negative integer space all read as the OOXML
/// default of zero.
std::uint32_t book_views_active_tab(const std::string& book_views_xml);

/// The `<workbookView>`s after the first, by position, whose `activeTab` is
/// past the last of `sheet_count` sheets.
std::vector<std::uint32_t> further_windows_past_last_sheet(const std::string& book_views_xml, std::size_t sheet_count);

/// Drops `tabSelected` from the `<sheetView>`s of `extra_views_xml` shown in
/// one of `windows`. The text stays when none carries it.
void deselect_in_windows(std::string& extra_views_xml, const std::vector<std::uint32_t>& windows);

/// Sets the first `<workbookView>`'s `activeTab` to `index` and clamps its
/// `firstSheet` down to `index` when it exceeds it. Every other attribute and
/// element is kept verbatim. An empty or unparsable fragment is replaced by
/// `<bookViews><workbookView activeTab="N"/></bookViews>`. False, with the
/// fragment as it was, when an XML allocation failed since the call began.
bool set_book_views_active_tab(std::string& book_views_xml, std::uint32_t index);

/// Applies the transform associated with each name's owning sheet. Workbook
/// scoped names and names whose owner is outside `per_sheet` use the explicit
/// `unowned_transform` policy instead of borrowing a sheet slot.
bool rewrite_defined_names(DefinedNameTable& names, const std::vector<const parser::RefTransform*>& per_sheet,
                           const parser::RefTransform& unowned_transform);

// Moves the ranges inside `sheet`'s retained worksheet content -- the raw
// `<extLst>`, the unmodelled `<worksheet>` children and the `.xlsb` tail
// records -- for a row/column edit, by the rule `shift_sqref_ranges` applies
// to the modelled sqrefs, or `cut_sqref_ranges` where Excel cuts. The sheet
// cannot do this in its own move: finding those ranges takes the
// file-format readers. Formulas in the same content move with
// `rewrite_sheet_metadata_formulas` against pre-edit coordinates, so call
// this after the sheet's own move. An x14 CF sqref moves as the legacy CF
// sqref does (`shift_cf_sqref_ranges`); a band edit copies no sparklines.
void shift_retained_extension_ranges(Sheet& sheet, const StructuralEdit& edit);

}  // namespace formulon

#endif  // FORMULON_WORKBOOK_REF_REWRITE_H_
