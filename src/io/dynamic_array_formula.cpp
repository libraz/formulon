#include "io/dynamic_array_formula.h"

#include <algorithm>
#include <functional>
#include <memory>
#include <string_view>
#include <utility>

#include "io/xml_utils.h"
#include "parser/parser.h"
#include "pugixml.hpp"
#include "sheet_name.h"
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

// Index in `wb.defined_names()` of the name `node` refers to from sheet
// `sheet_index`; `wb.defined_names().size()` when undefined.
std::size_t FindReferencedName(const Workbook& wb, std::size_t sheet_index, const parser::AstNode& node) {
  const std::string_view qualifier =
      node.kind() == parser::NodeKind::NameRef ? node.as_name_sheet() : std::string_view();
  const auto scope = static_cast<std::int32_t>(qualifier.empty() ? sheet_index : wb.sheet_index_by_name(qualifier));
  return FindDefinedName(wb.defined_names(), NameOf(node), scope);
}

// The shape `shapes` (in `wb.defined_names()` order) holds for the name `node`
// refers to from sheet `sheet_index`.
xlsb::NameShape LookupNameShape(const Workbook& wb, std::size_t sheet_index, const std::vector<xlsb::NameShape>& shapes,
                                const parser::AstNode& node) {
  const std::size_t found = FindReferencedName(wb, sheet_index, node);
  return found < shapes.size() ? shapes[found] : xlsb::NameShape{};
}

}  // namespace

std::size_t FindDefinedName(const std::vector<DefinedName>& names, std::string_view name, std::int32_t scope) {
  const auto resolve_in = [&](bool local) {
    return sheet_names::resolve_by(names.size(), [&](std::size_t i, sheet_names::Fold fold) {
      const bool in_scope = local ? names[i].local_sheet_id == scope : names[i].local_sheet_id < 0;
      return in_scope && sheet_names::same(names[i].name, name, fold);
    });
  };
  std::size_t found = scope >= 0 ? resolve_in(true) : sheet_names::kNotFound;
  if (found == sheet_names::kNotFound) {
    found = resolve_in(false);
  }
  return found == sheet_names::kNotFound ? names.size() : found;
}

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
  return marks->other.count(at) != 0U ? RecalcMark::kOther : RecalcMark::kNone;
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

std::uint32_t xldapr_cell_metadata_index(const std::vector<std::uint8_t>& metadata_xml) {
  pugi::xml_document doc;
  if (!load_xml_buffer(doc, metadata_xml, "dynamic_array_formula", "xl/metadata.xml")) {
    return 0U;
  }
  const pugi::xml_node root = doc.child("metadata");
  std::uint32_t xldapr_ordinal = 0U;
  std::uint32_t type_ordinal = 0U;
  for (pugi::xml_node type = root.child("metadataTypes").child("metadataType"); type;
       type = type.next_sibling("metadataType")) {
    ++type_ordinal;
    if (xldapr_ordinal == 0U && std::string_view(type.attribute("name").value()) == "XLDAPR") {
      xldapr_ordinal = type_ordinal;
    }
  }
  if (xldapr_ordinal == 0U) {
    return 0U;
  }
  std::uint32_t bk_index = 0U;
  for (pugi::xml_node bk = root.child("cellMetadata").child("bk"); bk; bk = bk.next_sibling("bk")) {
    ++bk_index;
    for (pugi::xml_node rc = bk.child("rc"); rc; rc = rc.next_sibling("rc")) {
      if (rc.attribute("t").as_uint(0U) == xldapr_ordinal) {
        return bk_index;
      }
    }
  }
  return 0U;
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
      : names_(wb.defined_names()),
        host_(workbook_host_recalc(wb)),
        shapes_(names_.size()),
        state_(names_.size(), State::kPending) {}

  void resolve(std::size_t i) {
    if (state_[i] != State::kPending) {
      return;
    }
    state_[i] = State::kResolving;
    const xlsb::NameShapes referenced = [this, i](const parser::AstNode& node) {
      const std::size_t found = FindDefinedName(names_, NameOf(node), names_[i].local_sheet_id);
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

  const std::vector<DefinedName>& names_;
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

xlsb::NameShapes name_shapes(const Workbook& wb, std::size_t sheet_index) {
  // A formula entry reads only the names it references, so resolve those
  // lazily. A cycle met on the way makes shapes order-dependent: fall back to
  // the whole set in index order, as `defined_name_shapes` resolves it.
  struct Lazy {
    std::unique_ptr<NameShapeResolver> resolver;
    bool complete = false;
  };
  auto lazy = std::make_shared<Lazy>();
  lazy->resolver = std::make_unique<NameShapeResolver>(wb);
  return [&wb, sheet_index, lazy](const parser::AstNode& node) {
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
  if (wb.host_function_count() == 0U) {
    return {};
  }
  return {[](const void* context, std::string_view name) {
            const auto& workbook = *static_cast<const Workbook*>(context);
            const std::optional<bool> recalc = workbook.host_function_recalc_always(name);
            if (!recalc.has_value()) {
              return xlsb::HostRecalc::kAbsent;
            }
            return *recalc ? xlsb::HostRecalc::kAlways : xlsb::HostRecalc::kRegistered;
          },
          &wb};
}

CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const parser::AstNode* root, const xlsb::NameShapes& names,
                                          xlsb::HostFunctionRecalc host, RecalcMark mark) {
  const xlsb::FormulaRecalcFlags formula =
      root != nullptr ? xlsb::formula_recalc_flags(*root, names, host) : xlsb::FormulaRecalcFlags{};
  const bool cycle = mark == RecalcMark::kCycle;
  const bool always = formula.always_calculates || (cycle && is_dynamic_array_formula(cell)) ||
                      is_blocked_spill_anchor(sheet, row, col, cell);
  return {always, always || cycle || (mark == RecalcMark::kOther && !formula.calls_registered_host)};
}

CellRecalcFlags formula_cell_recalc_flags(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                                          const xlsb::NameShapes& names, xlsb::HostFunctionRecalc host,
                                          RecalcMark mark) {
  if (cell.formula_text.empty()) {
    return {false, mark != RecalcMark::kNone};
  }
  Arena arena;
  const parser::AstNode* root = parser::parse_strict(strip_formula_prefix(cell.formula_text), arena);
  return formula_cell_recalc_flags(sheet, row, col, cell, root, names, host, mark);
}

bool entered_as_dynamic_array(const Workbook& wb, std::size_t sheet_index, const parser::AstNode& root) {
  return xlsb::formula_is_dynamic_array(root, name_shapes(wb, sheet_index));
}

}  // namespace io
}  // namespace formulon
