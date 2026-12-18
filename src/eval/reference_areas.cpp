#include "eval/reference_areas.h"

#include <optional>
#include <string>
#include <utility>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/builtin_names.h"
#include "eval/defined_name_resolve.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/range_resolvers.h"
#include "parser/ast.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

struct Resolver {
  Resolver(const Workbook& w, std::optional<std::size_t> host, const FunctionRegistry& reg)
      : wb(w), host_sheet(host), registry(reg) {}

  const Workbook& wb;
  std::optional<std::size_t> host_sheet;
  const FunctionRegistry& registry;
  Arena arena{kDefaultArenaChunkBytes, kMaxEvalArenaBytes};
  std::vector<SheetRect> areas;

  /// Maps a resolver sheet qualifier (empty = bound sheet) to a sheet index.
  Expected<std::size_t, const char*> sheet_of(std::string_view qualifier) const {
    if (qualifier.empty()) {
      if (!host_sheet.has_value()) {
        return "unqualified reference without a host sheet";
      }
      return *host_sheet;
    }
    const std::size_t index = wb.sheet_index_by_name(qualifier);
    if (index >= wb.sheet_count()) {
      return "unknown sheet";
    }
    return index;
  }

  Expected<void, const char*> push(std::string_view qualifier, std::uint32_t top, std::uint32_t left,
                                   std::uint32_t bottom, std::uint32_t right) {
    ASSIGN_OR_RETURN(const auto sheet, sheet_of(qualifier));
    areas.push_back(SheetRect{sheet, top, left, bottom, right});
    return Expected<void, const char*>::Ok();
  }

  /// Bare `Name`: an active name scope takes precedence; without a host sheet
  /// or one, workbook-scoped names only.
  const DefinedName* find_bare_name(std::string_view name, const EvalContext& ctx) const {
    if (host_sheet.has_value() || ctx.name_scope_sheet() >= 0) {
      return find_defined_name(ctx, name);
    }
    const std::size_t index = wb.defined_name_table().index().resolve(name, NameScope::book());
    return index == DefinedNameIndex::kNotFound ? nullptr : &wb.defined_names()[index];
  }

  Expected<void, const char*> resolve_name(const parser::AstNode& node, const EvalContext& ctx) {
    const DefinedName* def = nullptr;
    if (parser::is_self_book_name_ref(node)) {
      def = find_self_book_defined_name(wb, node.as_external_ref_name());
    } else if (!node.as_name_sheet().empty()) {
      def = find_sheet_defined_name(wb, node.as_name_sheet(), node.as_name());
    } else {
      def = find_bare_name(node.as_name(), ctx);
    }
    if (def == nullptr) {
      return "undefined name";
    }
    DefinedNameFrame frame;
    EvalContext body_ctx = ctx;
    ErrorCode err = ErrorCode::Ref;
    const parser::AstNode* body = prepare_defined_name_body(def, arena, ctx, &frame, &body_ctx, &err);
    if (body == nullptr) {
      return "unusable name body";
    }
    return resolve(*body, body_ctx);
  }

  Expected<void, const char*> resolve_spill(const parser::AstNode& node, const EvalContext& ctx) {
    std::string_view qualifier;
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    if (const parser::AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
      RefArea area{};
      ErrorCode err = ErrorCode::Ref;
      if (!eval_reference_area(*anchor, arena, registry, ctx, &qualifier, &area, &err)) {
        return "spill anchor is not a reference";
      }
      row = area.row_first;
      col = area.col_first;
    } else {
      const parser::Reference& ref = node.as_spill_ref();
      qualifier = ref.sheet;
      row = ref.row;
      col = ref.col;
    }
    ASSIGN_OR_RETURN(const auto sheet, sheet_of(qualifier));
    const SpillRegion* region = wb.sheet(sheet).spill_region_at_anchor(row, col);
    if (region == nullptr || region->rows == 0 || region->cols == 0) {
      return "no spill at anchor";
    }
    areas.push_back(SheetRect{sheet, row, col, row + region->rows - 1, col + region->cols - 1});
    return Expected<void, const char*>::Ok();
  }

  Expected<void, const char*> resolve(const parser::AstNode& node, const EvalContext& ctx) {
    switch (node.kind()) {
      case parser::NodeKind::UnionOp:
        for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
          RETURN_IF_ERROR(resolve(node.as_union_child(i), ctx));
        }
        return Expected<void, const char*>::Ok();
      case parser::NodeKind::NameRef:
        return resolve_name(node, ctx);
      case parser::NodeKind::ExternalRef:
        if (parser::is_self_book_name_ref(node)) {
          return resolve_name(node, ctx);
        }
        return "external reference";
      case parser::NodeKind::SpillRef:
        return resolve_spill(node, ctx);
      case parser::NodeKind::Ref:
      case parser::NodeKind::RangeOp:
      case parser::NodeKind::IntersectOp:
      case parser::NodeKind::Call:
        break;
      default:
        return "not a reference";
    }
    std::string_view qualifier;
    RefArea area{};
    ErrorCode err = ErrorCode::Ref;
    if (!eval_reference_area(node, arena, registry, ctx, &qualifier, &area, &err)) {
      return "not a reference";
    }
    return push(qualifier, area.row_first, area.col_first, area.row_last, area.col_last);
  }
};

Expected<std::vector<SheetRect>, const char*> ResolveAreas(const Workbook& wb, std::optional<std::size_t> host_sheet,
                                                           std::string_view formula, const FunctionRegistry& registry,
                                                           parser::AstNode* (*parse)(std::string_view, Arena&)) {
  formula = strip_formula_prefix(formula);
  if (wb.sheet_count() == 0 || (host_sheet.has_value() && *host_sheet >= wb.sheet_count())) {
    return "no such host sheet";
  }
  ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  Resolver resolver(wb, host_sheet, registry);
  const parser::AstNode* root = parse(formula, resolver.arena);
  if (root == nullptr) {
    return "unparseable";
  }
  const Sheet& bound = wb.sheet(host_sheet.value_or(0U));
  const EvalContext ctx = EvalContext::workbook_only(wb, bound);
  RETURN_IF_ERROR(resolver.resolve(*root, ctx));
  return std::move(resolver.areas);
}

}  // namespace

Expected<std::vector<SheetRect>, const char*> resolve_reference_areas(const Workbook& wb,
                                                                      std::optional<std::size_t> host_sheet,
                                                                      std::string_view formula,
                                                                      const FunctionRegistry& registry) {
  return ResolveAreas(wb, host_sheet, formula, registry, &parse_formula_entry);
}

Expected<std::vector<SheetRect>, const char*> resolve_name_body_areas(const Workbook& wb,
                                                                      std::optional<std::size_t> host_sheet,
                                                                      std::string_view body,
                                                                      const FunctionRegistry& registry) {
  return ResolveAreas(wb, host_sheet, body, registry, &parse_name_body);
}

}  // namespace eval
}  // namespace formulon
