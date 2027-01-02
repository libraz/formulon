//
// Collects the role of each cell in the sheet's shared-formula groups for an .xlsx save.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <vector>

#include "cell.h"
#include "io/dynamic_array_formula.h"
#include "io/ooxml_writer_cell.h"
#include "io/shared_formula_groups.h"
#include "io/xlsb/ptg_writer.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/dense_key_index.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"

namespace formulon {
namespace io {
namespace {

// ---------------------------------------------------------------------------
// Shared formulas
// ---------------------------------------------------------------------------

// `formula_root_for_save` of `cell` with `arena` cleared first; a parse lives until the next call on `arena`.
const parser::AstNode* CellFormulaRoot(const Cell& cell, Arena& arena) {
  arena.reset();
  return formula_root_for_save(cell, arena);
}

// A visited-cell key, column above row as the sheet's formula-cell index orders them, so the column-major walk
// probes within one block of the key table.
constexpr std::uint64_t VisitedKey(CellAddress at) noexcept {
  return (static_cast<std::uint64_t>(at.col) << 32U) | at.row;
}

// A formula cell of a shared-formula group.
struct GroupCell {
  CellAddress at;
  const Cell* cell;
};

// Whether `a` comes before `b` in row order.
bool RowOrderBefore(const CellAddress& a, const CellAddress& b) {
  return a.row != b.row ? a.row < b.row : a.col < b.col;
}

// The sharable members of the group over `ref` that no earlier group covered, in row order; the first is the
// master. The walk visits the formula cells inside `ref`, never its whole area, adding them to `seen` and their
// count to `*visited`.
std::vector<GroupCell> GroupMembers(const Sheet& sheet, const MergeRange& ref, DenseKeyIndex& seen,
                                    std::size_t* visited) {
  std::vector<GroupCell> members;
  const std::vector<Sheet::FormulaCellRef> cells =
      sheet.formula_cell_refs_in(ref.first_row, ref.first_col, ref.last_row, ref.last_col);
  *visited += cells.size();
  for (const Sheet::FormulaCellRef& found : cells) {
    if (!seen.insert(VisitedKey(found.at))) {
      continue;
    }
    const Cell* cell = found.cell;
    if (cell != nullptr && cell->shared_formula_member &&
        sharable_formula_cell(sheet, found.at.row, found.at.col, cell)) {
      members.push_back(GroupCell{found.at, cell});
    }
  }
  // The column-major walk already yields row order for a one-column or one-row ref.
  bool in_row_order = true;
  for (std::size_t i = 1; i < members.size() && in_row_order; ++i) {
    in_row_order = RowOrderBefore(members[i - 1].at, members[i].at);
  }
  if (in_row_order) {
    return members;
  }
  const auto by_row = [&members](std::uint32_t lhs, std::uint32_t rhs) {
    return RowOrderBefore(members[lhs].at, members[rhs].at);
  };
  std::vector<std::uint32_t> order;
  sorted_index_order(order, static_cast<std::uint32_t>(members.size()), make_index_less(by_row));
  apply_index_order(members, order);
  return members;
}

// Orders `entries` ascending by key. Keys are unique, since each cell joins one group at most, so no tie order
// matters; each key packs with its index into one integer for the plain integer sort.
void SortEntriesByKey(std::vector<SharedRoles::Entry>& entries) {
  bool ascending = true;
  for (std::size_t i = 1; i < entries.size() && ascending; ++i) {
    ascending = entries[i - 1].key < entries[i].key;
  }
  if (ascending) {
    return;
  }
  // `(row << 14 | col)` orders as `dynamic_array_cell_key` does while leaving 30 bits for the index.
  static_assert(Sheet::kMaxRows <= (1U << 20U) && Sheet::kMaxCols <= (1U << 14U), "packed shared-role key overflows");
  constexpr std::size_t kPackedIndexLimit = std::size_t{1} << 30U;
  if (entries.size() >= kPackedIndexLimit) {
    sort_by_index(entries,
                  [](const SharedRoles::Entry& lhs, const SharedRoles::Entry& rhs) { return lhs.key < rhs.key; });
    return;
  }
  std::vector<std::uint64_t> packed;
  packed.reserve(entries.size());
  for (std::size_t i = 0; i < entries.size(); ++i) {
    const std::uint64_t row = entries[i].key >> 32U;
    const std::uint64_t col = entries[i].key & 0xFFFFFFFFU;
    packed.push_back((((row << 14U) | col) << 30U) | i);
  }
  sort_ascending(packed);
  std::vector<std::uint32_t> order;
  order.reserve(packed.size());
  for (const std::uint64_t value : packed) {
    order.push_back(static_cast<std::uint32_t>(value & (kPackedIndexLimit - 1U)));
  }
  apply_index_order(entries, order);
}

// Whether `own` and `moved` format to the same text, call names compared with ASCII case folded as Excel groups
// them (measured); an identical tree answers without formatting either.
bool SameFormulaText(const parser::AstNode& own, const parser::AstNode& moved) {
  if (parser::ast_identical(own, moved, parser::CallNameFold::kAscii)) {
    assert(strings::to_ascii_lower(parser::format_formula(own)) ==
           strings::to_ascii_lower(parser::format_formula(moved)));
    return true;
  }
  return parser::format_formula(own) == parser::format_formula(moved);
}

}  // namespace

Expected<SharedRoles, Error> CollectSharedRoles(const Sheet& sheet, const xlsb::NameShapes& name_shapes,
                                                xlsb::HostFunctionRecalc host) {
  SharedRoles roles;
  std::vector<SharedRoles::Entry>& entries = roles.entries_;
  // One request of the most entries there can be: growing step by step holds the old and the new list at once.
  std::uint64_t covered = 0;
  for (const SharedFormulaGroup& group : sheet.shared_formula_groups()) {
    covered += (std::uint64_t{group.ref.last_row} - group.ref.first_row + 1U) *
               (std::uint64_t{group.ref.last_col} - group.ref.first_col + 1U);
  }
  if (covered != 0U) {
    const auto most = static_cast<std::size_t>(std::min<std::uint64_t>(covered, sheet.formula_cell_count()));
    // The list, the copy, packed keys and order that sort it, and the visited cells. A group's member lists are gone
    // before the sort and smaller than its blocks.
    HeapBlocks blocks = DenseKeyIndex::blocks_for(most);
    for (const std::size_t size :
         {sizeof(SharedRoles::Entry), sizeof(SharedRoles::Entry), sizeof(std::uint64_t), sizeof(std::uint32_t)}) {
      blocks.add(std::uint64_t{most} * size);
    }
    RETURN_IF_ERROR(check_heap(blocks));
    entries.reserve(most);
  }
  std::uint32_t next_si = 0;
  Arena master_arena;
  Arena member_arena;
  Arena shift_arena;
  DenseKeyIndex seen;
  std::size_t visited = 0;
  for (const SharedFormulaGroup& group : sheet.shared_formula_groups()) {
    if (visited > 2U * seen.size() + kSharedRevisitSlack) {
      break;
    }
    const MergeRange& ref = group.ref;
    const std::vector<GroupCell> members = GroupMembers(sheet, ref, seen, &visited);
    if (members.empty()) {
      continue;
    }
    const CellAddress* at = &members.front().at;
    const parser::AstNode* root = CellFormulaRoot(*members.front().cell, master_arena);
    // A group Excel would refuse to open is written cell by cell.
    if (root == nullptr || xlsb::formula_recalc_flags(*root, name_shapes, host).calls_registered_host ||
        unshared_reference(*root, SharedGroupSite::kXlsxSave)) {
      continue;
    }
    const std::uint32_t si = next_si++;
    const std::size_t master_entry = entries.size();
    entries.push_back({dynamic_array_cell_key(at->row, at->col), SharedRole{si, true, ref, at->row, at->col, 1U}});
    for (std::size_t i = 1; i < members.size(); ++i) {
      const std::uint32_t row = members[i].at.row;
      const std::uint32_t col = members[i].at.col;
      const parser::AstNode* own = CellFormulaRoot(*members[i].cell, member_arena);
      shift_arena.reset();
      const parser::AstNode* moved = parser::shift_relative_refs(
          *root, shift_arena, static_cast<std::int32_t>(row) - static_cast<std::int32_t>(at->row),
          static_cast<std::int32_t>(col) - static_cast<std::int32_t>(at->col));
      if (own != nullptr && moved != nullptr && SameFormulaText(*own, *moved)) {
        entries.push_back({dynamic_array_cell_key(row, col), SharedRole{si, false, ref, at->row, at->col, 0U}});
        ++entries[master_entry].role.members;
      }
    }
  }
  SortEntriesByKey(entries);
  return roles;
}

}  // namespace io
}  // namespace formulon
