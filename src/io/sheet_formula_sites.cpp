//
// Implementation of `io/sheet_formula_sites.h`.

#include "io/sheet_formula_sites.h"

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "io/sparkline_groups.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"

namespace formulon {
namespace io {

void ForEachSheetFormula(const Sheet& sheet, SheetFormulaVisit visit, void* ctx) {
  std::vector<std::uint32_t> rows;
  rows.reserve(sheet.rows().size());
  for (const auto& kv : sheet.rows()) {
    rows.push_back(kv.first);
  }
  sort_ascending(rows);
  for (const std::uint32_t row : rows) {
    for (const auto& [col, cell] : sheet.rows().at(row)) {
      const std::string_view body = strip_formula_prefix(cell.formula_text);
      if (!body.empty()) {
        const bool legacy =
            !cell.dynamic_array && cell.array_block_rows == 0U && sheet.spill_region_at_anchor(row, col) == nullptr;
        const parser::AstNode* tree = cell.tree ? &cell.tree->root() : nullptr;
        visit(ctx, body, legacy ? SheetFormulaSite::kLegacyCell : SheetFormulaSite::kCell, tree);
      }
    }
  }
  const auto visit_text = [visit, ctx](const std::string& text, SheetFormulaSite site) {
    if (!text.empty()) {
      visit(ctx, std::string_view(text), site, static_cast<const parser::AstNode*>(nullptr));
    }
  };
  for (const cf::ConditionalFormat& format : sheet.conditional_formats()) {
    for (const cf::CFRule& rule : format.rules) {
      cf::for_each_rule_formula(rule,
                                [&visit_text](const std::string& text) { visit_text(text, SheetFormulaSite::kRule); });
      if (RuleAddsOwnRange(rule)) {
        visit(ctx, std::string_view(), SheetFormulaSite::kOwnRange, static_cast<const parser::AstNode*>(nullptr));
      }
    }
  }
  for (const DataValidation& dv : sheet.validations()) {
    visit_text(dv.formula1, SheetFormulaSite::kRule);
    visit_text(dv.formula2, SheetFormulaSite::kRule);
    if (ValidationAddsOwnRange(dv)) {
      visit(ctx, std::string_view(), SheetFormulaSite::kOwnRange, static_cast<const parser::AstNode*>(nullptr));
    }
  }
  for (const SparklineGroup& group : read_sparkline_groups(sheet.ext_lst_xml())) {
    visit_text(group.date_axis_ref, SheetFormulaSite::kCell);
    for (const SparklineItem& item : group.items) {
      visit_text(item.formula, SheetFormulaSite::kCell);
    }
  }
}

void ForEachTableFormula(const Workbook& wb, TableFormulaVisit visit, void* ctx) {
  for (const TableMetadata& table : wb.tables()) {
    for (const TableColumn& column : table.columns) {
      for (const std::string* text : {&column.calculated_column_formula, &column.totals_row_formula}) {
        if (!text->empty()) {
          visit(ctx, std::string_view(*text), table.sheet_index);
        }
      }
    }
  }
}

}  // namespace io
}  // namespace formulon
