#include "io/dynamic_array_formula.h"

#include <algorithm>
#include <cassert>
#include <cstdint>
#include <functional>
#include <memory>
#include <string_view>
#include <utility>
#include <vector>

#include "defined_name_table.h"
#include "formula_tree.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "utils/arena.h"
#include "utils/formula_text.h"

namespace formulon {
namespace io {
namespace {

// What a defined name's parsed formula shows of it without evaluation; null is a failed parse.
xlsb::NameShape NameFormulaShape(const parser::AstNode* body) {
  xlsb::NameShape shape;
  if (body == nullptr) {
    return shape;
  }
  if (body->kind() == parser::NodeKind::Literal && body->as_literal().is_number()) {
    shape.positive_int = xlsb::positive_ptg_int(body->as_literal().as_number());
  }
  shape.computed = xlsb::name_formula_computes_value(*body);
  if (body->kind() == parser::NodeKind::UnaryOp) {
    body = &body->as_unary_operand();
  }
  auto extent = [&shape](const parser::Reference& a, const parser::Reference& b) {
    shape.rows = a.is_full_col ? Sheet::kMaxRows : (a.row > b.row ? a.row - b.row : b.row - a.row) + 1U;
    shape.cols = a.is_full_row ? Sheet::kMaxCols : (a.col > b.col ? a.col - b.col : b.col - a.col) + 1U;
  };
  switch (body->kind()) {
    case parser::NodeKind::Literal:
    case parser::NodeKind::ErrorLiteral:
      shape.scalar = true;
      break;
    case parser::NodeKind::Ref:
      extent(body->as_ref(), body->as_ref());
      shape.scalar = shape.rows == 1U && shape.cols == 1U;
      break;
    case parser::NodeKind::Ref3D:
      shape.scalar = !body->as_ref3d_is_range() && body->as_ref3d_sheet_begin() == body->as_ref3d_sheet_end();
      break;
    case parser::NodeKind::RangeOp:
      if (body->as_range_arity() == 2U && body->as_range_operand(0).kind() == parser::NodeKind::Ref &&
          body->as_range_operand(1).kind() == parser::NodeKind::Ref) {
        extent(body->as_range_operand(0).as_ref(), body->as_range_operand(1).as_ref());
      }
      break;
    default:
      break;
  }
  return shape;
}

// The defined name a `NameRef`, `[0]!Name` or name-call node refers to.
std::string_view NameOf(const parser::AstNode& node) {
  switch (node.kind()) {
    case parser::NodeKind::NameRef:
      return node.as_name();
    case parser::NodeKind::Call:
      return node.as_call_name();
    default:
      return node.as_external_ref_name();
  }
}

// The entry the name `node` refers to from sheet scope `scope` (-1 for the workbook's); `[0]!Name` resolves as the
// evaluator resolves it.
std::size_t ResolveNodeName(const DefinedNameIndex& index, const parser::AstNode& node, std::int32_t scope,
                            std::size_t sheet_count) {
  if (parser::is_self_book_name_ref(node)) {
    return index.resolve_self_book(NameOf(node), sheet_count);
  }
  return index.resolve_local_then_book(NameOf(node), scope);
}

// Index in `wb.defined_names()` of the name `node` refers to from sheet
// `sheet_index`; `DefinedNameIndex::kNotFound` when undefined.
std::size_t FindReferencedName(const Workbook& wb, std::size_t sheet_index, const parser::AstNode& node) {
  const std::string_view qualifier =
      node.kind() == parser::NodeKind::NameRef ? node.as_name_sheet() : std::string_view();
  const auto scope = static_cast<std::int32_t>(qualifier.empty() ? sheet_index : wb.sheet_index_by_name(qualifier));
  return ResolveNodeName(wb.defined_name_table().index(), node, scope, wb.sheet_count());
}

// The shape `shapes` (in `wb.defined_names()` order) holds for the name `node`
// refers to from sheet `sheet_index`.
xlsb::NameShape LookupNameShape(const Workbook& wb, std::size_t sheet_index, const std::vector<xlsb::NameShape>& shapes,
                                const parser::AstNode& node) {
  const std::size_t found = FindReferencedName(wb, sheet_index, node);
  return found < shapes.size() ? shapes[found] : xlsb::NameShape{};
}

}  // namespace

bool is_dynamic_array_formula(const Cell& cell) {
  return cell.dynamic_array && !cell.formula_text.empty();
}

RecalcMark recalc_mark_at(const Workbook::SavedRecalcMarks* marks, std::uint32_t row, std::uint32_t col) {
  if (marks == nullptr) {
    return RecalcMark::kNone;
  }
  const CellAddress at{row, col};
  if (marks->cycle.count(at) != 0U) {
    return RecalcMark::kCycle;
  }
  if (marks->volatile_chain.count(at) != 0U) {
    return RecalcMark::kVolatile;
  }
  return marks->stale.count(at) != 0U ? RecalcMark::kStale : RecalcMark::kNone;
}

bool has_dynamic_array_formula(const Workbook& wb) {
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const auto& [row, cells] : wb.sheet(i).rows()) {
      (void)row;
      for (const auto& [col, cell] : cells) {
        (void)col;
        if (is_dynamic_array_formula(cell)) {
          return true;
        }
      }
    }
  }
  return false;
}

void apply_loaded_dynamic_array_marks(Sheet& sheet, const std::unordered_set<std::uint64_t>& marked) {
  for (const CellAddress address : sheet.all_formula_cells()) {
    const bool dynamic = marked.count(dynamic_array_cell_key(address.row, address.col)) != 0U;
    sheet.set_cell_dynamic_array(address.row, address.col, dynamic);
    const SpillRegion* block = dynamic ? nullptr : sheet.spill_region_at_anchor(address.row, address.col);
    sheet.set_cell_array_block(address.row, address.col, block != nullptr ? block->rows : 0U,
                               block != nullptr ? block->cols : 0U);
  }
}

namespace {

// Resolves defined-name shapes on demand. fCalcExp and constant recalculation
// follow the names a formula refers to, so they resolve in dependency order;
// a name reached again while it is being resolved counts as clear, and its
// own shape is set before its references are walked, so a name in a cycle
// reads it. Only a cycle makes a shape depend on resolution order, which
// `cyclic` records.
class NameShapeResolver {
 public:
  explicit NameShapeResolver(const Workbook& wb)
      : table_(wb.defined_name_table()),
        names_(table_.entries()),
        sheet_count_(wb.sheet_count()),
        host_(workbook_host_recalc(wb)),
        shapes_(names_.size()),
        state_(names_.size(), State::kPending) {}

  void resolve(std::size_t i) {
    if (state_[i] != State::kPending) {
      return;
    }
    state_[i] = State::kResolving;
    const xlsb::NameShapes referenced = [this, i](const parser::AstNode& node) {
      const std::size_t found = ResolveNodeName(table_.index(), node, names_[i].local_sheet_id, sheet_count_);
      if (found >= names_.size()) {
        return xlsb::NameShape{};
      }
      resolve(found);
      xlsb::NameShape shape = shapes_[found];
      if (state_[found] != State::kDone) {
        cyclic_ = true;
        shape.calc_exp = shape.always_calculates = shape.calls_registered_host = false;
      }
      return shape;
    };
    Arena arena;
    const parser::AstNode* body =
        parser::parse_strict(strip_formula_prefix(names_[i].formula), arena, parser::name_body_options());
    shapes_[i] = NameFormulaShape(body);
    shapes_[i].defined = true;
    if (body != nullptr) {
      shapes_[i].calc_exp = xlsb::name_sets_calc_exp(*body, referenced);
      const xlsb::FormulaRecalcFlags recalc = xlsb::formula_recalc_flags(*body, referenced, host_);
      shapes_[i].always_calculates = recalc.always_calculates;
      shapes_[i].calls_registered_host = recalc.calls_registered_host;
    }
    state_[i] = State::kDone;
  }

  void resolve_all() {
    for (std::size_t i = 0; i < names_.size(); ++i) {
      resolve(i);
    }
  }

  bool cyclic() const noexcept { return cyclic_; }
  const std::vector<xlsb::NameShape>& shapes() const noexcept { return shapes_; }
  std::vector<xlsb::NameShape> take_shapes() noexcept { return std::move(shapes_); }

 private:
  enum class State : std::uint8_t { kPending, kResolving, kDone };

  const DefinedNameTable& table_;
  const std::vector<DefinedName>& names_;
  std::size_t sheet_count_;
  xlsb::HostFunctionRecalc host_;
  std::vector<xlsb::NameShape> shapes_;
  std::vector<State> state_;
  bool cyclic_ = false;
};

}  // namespace

std::vector<xlsb::NameShape> defined_name_shapes(const Workbook& wb) {
  NameShapeResolver resolver(wb);
  resolver.resolve_all();
  return resolver.take_shapes();
}

// A formula reads only the names it references, so they resolve lazily. A
// cycle met on the way makes shapes order-dependent: fall back to the whole set
// in index order, as `defined_name_shapes` resolves it.
struct NameShapePass::State {
  explicit State(const Workbook& wb) : resolver(std::make_unique<NameShapeResolver>(wb)) {}
  std::unique_ptr<NameShapeResolver> resolver;
  bool complete = false;
};

NameShapePass::NameShapePass(const Workbook& wb) : wb_(wb), state_(std::make_shared<State>(wb)) {}

xlsb::NameShapes NameShapePass::for_sheet(std::size_t sheet_index) const {
  return [&wb = wb_, sheet_index, lazy = state_](const parser::AstNode& node) {
    const std::size_t found = FindReferencedName(wb, sheet_index, node);
    if (found >= wb.defined_names().size()) {
      return xlsb::NameShape{};
    }
    if (!lazy->complete) {
      lazy->resolver->resolve(found);
      if (lazy->resolver->cyclic()) {
        lazy->resolver = std::make_unique<NameShapeResolver>(wb);
        lazy->resolver->resolve_all();
        lazy->complete = true;
      }
    }
    return lazy->resolver->shapes()[found];
  };
}

xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index) {
  return NameShapePass(wb).for_sheet(sheet_index);
}

xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index, const std::vector<xlsb::NameShape>& shapes) {
  return [&wb, sheet_index, &shapes](const parser::AstNode& node) {
    return LookupNameShape(wb, sheet_index, shapes, node);
  };
}

namespace {

// A dynamic-array anchor whose spill is blocked always recalculates.
bool is_blocked_spill_anchor(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell) {
  if (!is_dynamic_array_formula(cell)) {
    return false;
  }
  const std::vector<CellAddress> blocked = sheet.blocked_spill_anchors_intersecting(row, col, 1U, 1U);
  return std::any_of(blocked.begin(), blocked.end(),
                     [&](const CellAddress& a) { return a.row == row && a.col == col; });
}

}  // namespace

xlsb::HostFunctionRecalc workbook_host_recalc(const Workbook& wb) {
  const ExcelHost excel = wb.excel_profile().host;
  if (wb.host_function_count() == 0U) {
    return {nullptr, nullptr, excel};
  }
  return {[](const void* context, std::string_view name) {
            const auto& workbook = *static_cast<const Workbook*>(context);
            const std::optional<bool> recalc = workbook.host_function_recalc_always(name);
            if (!recalc.has_value()) {
              return xlsb::HostRecalc::kAbsent;
            }
            return *recalc ? xlsb::HostRecalc::kAlways : xlsb::HostRecalc::kRegistered;
          },
          &wb, excel};
}

#ifndef NDEBUG
namespace {

/// True when `a` and `b` agree node for node on kind, source range, grouping
/// parentheses and children (array elements included).
bool same_tree_shape(const parser::AstNode& a, const parser::AstNode& b) {
  std::vector<std::pair<const parser::AstNode*, const parser::AstNode*>> pending{{&a, &b}};
  while (!pending.empty()) {
    const auto [x, y] = pending.back();
    pending.pop_back();
    const std::uint32_t count = parser::detail::ast_child_count(*x);
    if (x->kind() != y->kind() || x->range().start != y->range().start || x->range().end != y->range().end ||
        x->paren_depth() != y->paren_depth() || count != parser::detail::ast_child_count(*y)) {
      return false;
    }
    for (std::uint32_t i = 0; i < count; ++i) {
      pending.emplace_back(&parser::detail::ast_child_at(*x, i), &parser::detail::ast_child_at(*y, i));
    }
  }
  return true;
}

/// True when `cell`'s kept tree is the tree of its stored text: same shape
/// and same canonical spelling as a fresh strict parse.
bool kept_tree_matches_text(const Cell& cell) {
  Arena arena;
  const parser::AstNode* fresh = parser::parse_strict(strip_formula_prefix(cell.formula_text), arena);
  const parser::AstNode& kept = cell.tree->root();
  return fresh != nullptr && same_tree_shape(kept, *fresh) &&
         parser::format_formula(kept) == parser::format_formula(*fresh);
}

}  // namespace
#endif

const parser::AstNode* formula_root_for_save(const Cell& cell, Arena& arena) {
  if (cell.tree != nullptr) {
    assert(kept_tree_matches_text(cell));
    return &cell.tree->root();
  }
  const std::string_view body = strip_formula_prefix(cell.formula_text);
  return body.empty() ? nullptr : parser::parse_strict(body, arena);
}

CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const parser::AstNode* root, const xlsb::NameShapes& names,
                                          xlsb::HostFunctionRecalc host, RecalcMark mark) {
  const xlsb::FormulaRecalcFlags formula =
      root != nullptr ? xlsb::formula_recalc_flags(*root, names, host) : xlsb::FormulaRecalcFlags{};
  const bool cycle = mark == RecalcMark::kCycle;
  const bool reads_volatile = mark == RecalcMark::kVolatile && !formula.calls_registered_host;
  const bool stale = mark == RecalcMark::kStale && !formula.calls_registered_host;
  // A stale legacy array anchor takes aca only when it was entered and not calculated since.
  const bool uncalculated_array = stale && cell.uncalculated_since_entry && cell.array_block_rows != 0U;
  const bool always = formula.always_calculates ||
                      ((cycle || reads_volatile || stale) && is_dynamic_array_formula(cell)) || uncalculated_array ||
                      is_blocked_spill_anchor(sheet, row, col, cell);
  return {always, always || cycle || reads_volatile || stale};
}

CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const xlsb::NameShapes& names, xlsb::HostFunctionRecalc host,
                                          RecalcMark mark) {
  if (cell.formula_text.empty()) {
    return {false, mark != RecalcMark::kNone};
  }
  Arena arena;  // holds the parse when the cell keeps no tree, until the flags return
  return formula_cell_recalc_flags(sheet, row, col, cell, formula_root_for_save(cell, arena), names, host, mark);
}

bool entered_as_dynamic_array(const Workbook& wb, std::size_t sheet_index, const parser::AstNode& root) {
  return xlsb::formula_is_dynamic_array(root, name_shapes(wb, sheet_index));
}

}  // namespace io
}  // namespace formulon
