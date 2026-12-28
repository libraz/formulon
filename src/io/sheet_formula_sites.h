//
// The formulas a sheet part and a workbook's tables carry, visited in the order Excel numbers ExternSheet entries.

#ifndef FORMULON_IO_SHEET_FORMULA_SITES_H_
#define FORMULON_IO_SHEET_FORMULA_SITES_H_

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <type_traits>

#include "cf/cf_types.h"
#include "parser/ast.h"
#include "sheet.h"
#include "table.h"
#include "utils/formula_text.h"
#include "workbook.h"

namespace formulon {
namespace io {

/// Where a formula `ForEachSheetFormula` visits lives.
enum class SheetFormulaSite : std::uint8_t {
  kCell,        // a cell formula in a dynamic-array, CSE or spill form, or a sparkline formula
  kLegacyCell,  // a cell formula the writer encodes in the legacy form
  kRule,        // a conditional-format or data-validation formula
  kOwnRange,    // no formula: the point where the sheet's own range joins the ExternSheet table
};

/// Whether a threshold is measured against the values of the rule's range (min, max, percent, percentile) rather
/// than stated (a number or a formula).
inline bool ThresholdReadsRange(const cf::CfValueObject& v) {
  return v.type != cf::CfvoType::Number && v.type != cf::CfvoType::Formula;
}

/// Whether a conditional-format rule adds its sheet's own range after its formulas: a scale, bar or icon set does
/// when a threshold reads the range, every other kind but an expression or cell-value rule always does.
inline bool RuleAddsOwnRange(const cf::CFRule& rule) {
  if (rule.color_scale) {
    return std::any_of(rule.color_scale->thresholds.begin(), rule.color_scale->thresholds.end(), ThresholdReadsRange);
  }
  if (rule.data_bar) {
    return ThresholdReadsRange(rule.data_bar->min) || ThresholdReadsRange(rule.data_bar->max);
  }
  if (rule.icon_set) {
    return ThresholdReadsRange(rule.icon_set->floor) ||
           std::any_of(rule.icon_set->thresholds.begin(), rule.icon_set->thresholds.end(), ThresholdReadsRange);
  }
  return rule.type != cf::RuleType::Expression && rule.type != cf::RuleType::CellIs;
}

/// Whether a data validation adds its sheet's own range after its formulas: any with a formula, except a list of
/// literal items.
inline bool ValidationAddsOwnRange(const DataValidation& dv) {
  constexpr std::uint8_t kListType = 3;
  if (dv.formula1.empty() && dv.formula2.empty()) {
    return false;
  }
  return dv.type != kListType || strip_formula_prefix(dv.formula1).substr(0, 1) != "\"";
}

/// The callback of `ForEachSheetFormula`; `ctx` is the pointer passed to the walk.
using SheetFormulaVisit = void (*)(void* ctx, std::string_view text, SheetFormulaSite site,
                                   const parser::AstNode* tree);

/// Calls `visit(text, site, tree)` with the text (no leading `=`) of every
/// formula a sheet part carries, in the order Excel numbers ExternSheet entries: cell
/// formulas in row-major order, then each conditional-format rule's formulas
/// and thresholds, then data-validation formulas, then sparkline formulas.
/// A `kOwnRange` visit (empty text) follows a rule or validation that adds the
/// sheet's own range. `tree` is the cell's kept parse tree in a cell visit and
/// null for every other visit. The name and ExternSheet tables are both built
/// over this one walk, so every formula the sheet writer encodes finds its entries.
void ForEachSheetFormula(const Sheet& sheet, SheetFormulaVisit visit, void* ctx);

/// The `SheetFormulaVisit` that calls the callable of type `Visit` at `ctx`.
template <typename Visit>
void CallSheetFormulaVisit(void* ctx, std::string_view text, SheetFormulaSite site, const parser::AstNode* tree) {
  (*static_cast<Visit*>(ctx))(text, site, tree);
}

/// The walk above for a callable `visit(text, site, tree)`.
template <typename Visit>
void ForEachSheetFormula(const Sheet& sheet, Visit&& visit) {
  ForEachSheetFormula(sheet, &CallSheetFormulaVisit<std::remove_reference_t<Visit>>,
                      const_cast<void*>(static_cast<const void*>(&visit)));
}

/// The callback of the table formula walks; `ctx` is the pointer passed to the walk.
using TableFormulaVisit = void (*)(void* ctx, std::string_view text, std::size_t sheet_index);

/// Calls `visit` with the text and sheet of every calculated-column and
/// totals-row formula of `wb`'s tables.
void ForEachTableFormula(const Workbook& wb, TableFormulaVisit visit, void* ctx);

/// The `TableFormulaVisit` that calls the callable of type `Visit` at `ctx`.
template <typename Visit>
void CallTableFormulaVisit(void* ctx, std::string_view text, std::size_t sheet_index) {
  (*static_cast<Visit*>(ctx))(text, sheet_index);
}

/// The walk above for a callable `visit(text, sheet_index)`.
template <typename Visit>
void ForEachTableFormula(const Workbook& wb, Visit&& visit) {
  ForEachTableFormula(wb, &CallTableFormulaVisit<std::remove_reference_t<Visit>>,
                      const_cast<void*>(static_cast<const void*>(&visit)));
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_SHEET_FORMULA_SITES_H_
