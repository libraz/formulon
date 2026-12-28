#include "eval/lookups/common.h"

#include <cstddef>
#include <cstdint>
#include <string_view>
#include <vector>

#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/external_ref.h"
#include "eval/function_registry.h"
#include "eval/jp_fold.h"
#include "eval/lazy_impls.h"
#include "eval/lift_form.h"
#include "eval/name_env_resolve.h"
#include "eval/range_args.h"
#include "eval/structured_ref_project.h"
#include "eval/wildcard.h"
#include "excel_locale.h"
#include "external_book.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "utils/rect_iterator.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "value.h"

namespace formulon {
namespace eval {

Value promote_array_result_cell(const Value& value) {
  return value.promote_reference_blank_to_value_array();
}

Value eval_lookup_value(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  const Value lookup = eval_node(call.as_call_arg(0), arena, registry, ctx);
  note_element_argument(call.as_call_arg(0), ctx);
  return lookup;
}

bool is_reference_token(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
      return true;
    case parser::NodeKind::RangeOp:
      return node.as_range_arity() == 2U && node.as_range_operand(0).kind() == parser::NodeKind::Ref &&
             node.as_range_operand(1).kind() == parser::NodeKind::Ref;
    default:
      return false;
  }
}

bool is_one_area_ref(const Value& value) {
  return value.is_ref() && value.ref_form() == RefForm::kArea && value.as_ref().book == 0U;
}

namespace {

// The endpoints of a whole column or row a name stood for, evaluated in place to a literal. A reference INDIRECT or
// OFFSET gave, or a bounded one, is read by its cells.
bool literal_axis_endpoints(const parser::AstNode& node, const EvalContext& ctx, parser::Reference* lhs,
                            parser::Reference* rhs) {
  if (!literal_ref_endpoints(node, ctx, lhs, rhs) || node.as_literal().ref_is_dynamic()) {
    return false;
  }
  return lhs->is_full_col || lhs->is_full_row;
}

}  // namespace

Expected<bool, ErrorCode> resolve_reference_table(const parser::AstNode& arg, Arena& arena, const EvalContext& ctx,
                                                  ReferenceTable* out, TableWalk walk) {
  const parser::AstNode& node = whole_axis_reference_node(arg, arena, ctx);
  const parser::Reference* external_lhs = nullptr;
  const parser::Reference* external_rhs = nullptr;
  if (external_ref_declared_endpoints(node, &external_lhs, &external_rhs)) {
    ASSIGN_OR_RETURN(const auto external, resolve_external_rect(node, ctx));
    out->lhs = *external_lhs;
    out->rhs = *external_rhs;
    out->declared = external.declared;
    out->walked = external.walked;
    out->external_book = external.book;
    out->external_sheet = external.sheet;
    return true;
  }
  if (!reference_endpoint_pair(node, &out->lhs, &out->rhs, ctx) &&
      !literal_axis_endpoints(node, ctx, &out->lhs, &out->rhs)) {
    return false;
  }
  ASSIGN_OR_RETURN(const auto declared, ctx.declared_range_rect(out->lhs, out->rhs));
  out->declared = declared;
  out->walk_pending = true;
  if (walk == TableWalk::kNow) {
    const auto walked = walk_reference_table(out, ctx);
    if (!walked) {
      return walked.error();
    }
  }
  return true;
}

Expected<void, ErrorCode> walk_reference_table(ReferenceTable* table, const EvalContext& ctx) {
  if (!table->walk_pending) {
    return Expected<void, ErrorCode>::Ok();
  }
  const auto walked = ctx.walked_range_rect(table->lhs, table->rhs);
  if (!walked) {
    return Expected<void, ErrorCode>::Err(walked.error());
  }
  if (walked.value().has_value()) {
    table->walked = *walked.value();
  } else {
    table->walked = table->declared;
    if (table->walked.rows() == Sheet::kMaxRows) {
      table->walked.row_last = table->walked.row_first;
    } else {
      table->walked.col_last = table->walked.col_first;
    }
  }
  table->walk_pending = false;
  return Expected<void, ErrorCode>::Ok();
}

Expected<std::vector<Value>, ErrorCode> read_table_block(const ReferenceTable& table, std::uint32_t row_first,
                                                         std::uint32_t row_last, std::uint32_t col_first,
                                                         std::uint32_t col_last, Arena& arena,
                                                         const FunctionRegistry& registry, const EvalContext& ctx) {
  if (table.external_book != nullptr) {
    // The same ceiling `expand_range` refuses a local rectangle with.
    const std::uint64_t rows = static_cast<std::uint64_t>(row_last - row_first) + 1U;
    const std::uint64_t total = rows * (static_cast<std::uint64_t>(col_last - col_first) + 1U);
    if (total > kMaxRangeExpansionCells) {
      note_unknown_error_origin();
      return ErrorCode::Calc;
    }
    std::vector<Value> cells;
    cells.reserve(static_cast<std::size_t>(total));
    for (const utils::RectCoord cell : utils::RectRange(row_first, col_first, row_last, col_last)) {
      cells.push_back(read_external_cell(*table.external_book, table.external_sheet, cell.row, cell.col, arena));
    }
    return cells;
  }
  parser::Reference lhs = table.lhs;
  parser::Reference rhs = table.rhs;
  lhs.is_full_col = lhs.is_full_row = false;
  rhs.is_full_col = rhs.is_full_row = false;
  lhs.row = row_first;
  lhs.col = col_first;
  rhs.row = row_last;
  rhs.col = col_last;
  return ctx.expand_range(lhs, rhs, arena, registry);
}

Value read_table_cell(const ReferenceTable& table, std::uint32_t row, std::uint32_t col, Arena& arena,
                      const FunctionRegistry& registry, const EvalContext& ctx) {
  const std::uint32_t sheet_row = table.declared.row_first + row;
  const std::uint32_t sheet_col = table.declared.col_first + col;
  if (table.external_book != nullptr) {
    return read_external_cell(*table.external_book, table.external_sheet, sheet_row, sheet_col, arena);
  }
  // The one-cell read `expand_range` makes: the merged sheet qualifier, and a
  // blank marked as a copied grid cell.
  ASSIGN_OR_RETURN_WITH(const std::string_view sheet,
                        merge_sheet_qualifiers(table.lhs.sheet, table.rhs.sheet, ctx.workbook(), ctx.current_sheet()),
                        Value::error);
  parser::Reference cell = table.lhs;
  cell.sheet = sheet;
  cell.is_full_col = cell.is_full_row = false;
  cell.row = sheet_row;
  cell.col = sheet_col;
  const Value value = ctx.resolve_ref(cell, arena, registry);
  return value.is_blank() ? Value::blank(BlankGridProjection::kReferenceGridZero) : value;
}

std::string lookup_wildcard_key(std::string_view text, ExcelProfile profile) {
  if (width_folding(profile) == WidthFolding::kMac) {
    return fold_and_lower_per_code_point(text);
  }
  return strings::to_ascii_lower(text);
}

PreparedTextQuery prepare_text_query(std::string_view raw, ExcelProfile profile, CollationStrength strength) {
  if (scan_has_wildcard(raw)) {
    return PreparedTextQuery{true, lookup_wildcard_key(raw, profile), strength, std::nullopt};
  }
  PreparedTextQuery query{false, unescape_wildcard_literal(raw), strength, std::nullopt};
  query.literal.emplace(query.prepared, profile, strength);
  return query;
}

bool prepared_text_query_matches(const Value& cell, const PreparedTextQuery& query, ExcelProfile profile) {
  if (!cell.is_text()) {
    return false;
  }
  if (query.has_pattern) {
    return wildcard_match(query.prepared, lookup_wildcard_key(cell.as_text(), profile));
  }
  return query.literal->compare(cell.as_text()) == 0;
}

}  // namespace eval
}  // namespace formulon
