// Equivalence of the structural-edit re-key with a fresh registration.
//
// Each case builds the same workbook twice and applies a row/column edit to the second through the workbook.
// The first workbook's engine then takes the re-key path: the formulas the edit removes are unregistered, the
// formulas whose extraction is not "old dependencies moved by the cell rule" register again, and the rest move
// in place. Its digest must equal that of an engine that registers every formula of the edited workbook from
// scratch. Which formulas register again is computed here by comparing extractions, which is the contract the
// caller's classification has to meet.

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <memory>
#include <optional>
#include <string>
#include <tuple>
#include <utility>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "eval/builtin_names.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/structural_edit_shape.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/band.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

enum class Op : std::uint8_t { kInsert, kDelete };
enum class Axis : std::uint8_t { kRow, kCol };
enum class Extent : std::uint8_t { kWhole, kBand };
// Where the edit meets the referenced block C5:F14.
enum class Position : std::uint8_t { kBefore, kInside, kStraddle, kAfter };
enum class Names : std::uint8_t { kNone, kTranslated, kUnqualified, kChanged };
enum class Volatile : std::uint8_t { kNone, kRand, kIndirect, kOffset };
enum class Tables : std::uint8_t { kNone, kThisRowCrossSheet, kViaName };

struct Features {
  bool whole_axis_ref = true;
  Names names = Names::kTranslated;
  bool three_d = true;
  Volatile volatiles = Volatile::kIndirect;
  bool spill = true;
  Tables tables = Tables::kThisRowCrossSheet;
  bool cross_sheet_reader = true;
};

struct EditShape {
  Op op = Op::kInsert;
  Axis axis = Axis::kRow;
  Extent extent = Extent::kWhole;
  Position position = Position::kInside;
};

struct FormulaAt {
  std::size_t sheet;
  const char* cell;
  const char* text;
};

std::vector<FormulaAt> FormulasFor(const Features& f) {
  std::vector<FormulaAt> out = {{0U, "H20", "=SUM(C5:F14)"}, {0U, "H21", "=C7+D12"}, {0U, "H22", "=SUM(C5:C3000)"},
                                {0U, "H23", "=A1*2"},        {0U, "J30", "=H20+1"},  {0U, "C9", "=D10*2"}};
  if (f.whole_axis_ref) {
    out.push_back({0U, "H24", "=SUM(C:C)+SUM(7:7)"});
  }
  switch (f.names) {
    case Names::kNone:
      break;
    case Names::kTranslated:
      out.push_back({0U, "H25", "=SUM(Rate)"});
      break;
    case Names::kUnqualified:
      out.push_back({0U, "H26", "=Loc*2"});
      out.push_back({1U, "F2", "=Loc"});
      break;
    case Names::kChanged:
      out.push_back({0U, "H25", "=SUM(Span)"});
      break;
  }
  if (f.three_d) {
    out.push_back({0U, "H27", "=SUM(Sheet1:Sheet2!C6)"});
  }
  switch (f.volatiles) {
    case Volatile::kNone:
      break;
    case Volatile::kRand:
      out.push_back({0U, "H28", "=RAND()+C6"});
      break;
    case Volatile::kIndirect:
      out.push_back({0U, "H29", "=INDIRECT(\"C6\")+D7"});
      break;
    case Volatile::kOffset:
      out.push_back({0U, "H31", "=SUM(OFFSET(C5,1,1,2,2))"});
      break;
  }
  if (f.spill) {
    out.push_back({0U, "L5", "=C5:C8*2"});
    out.push_back({0U, "N5", "=SEQUENCE(3)"});
  }
  switch (f.tables) {
    case Tables::kNone:
      break;
    case Tables::kThisRowCrossSheet:
      out.push_back({0U, "H36", "=T[@Y]"});
      break;
    case Tables::kViaName:
      out.push_back({0U, "H37", "=SUM(TX)"});
      break;
  }
  if (f.cross_sheet_reader) {
    out.push_back({1U, "D3", "=Sheet1!C6+SUM(Sheet1!C5:F14)"});
  }
  return out;
}

Workbook Build(const Features& f) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Rate", "=Sheet1!$C$5:$C$9", -1, false, ""});
  names.push_back(DefinedName{"Loc", "=$D$6", -1, false, ""});
  names.push_back(DefinedName{"Span", "=Sheet1!$B$7:$E$12", -1, false, ""});
  names.push_back(DefinedName{"TX", "=T[X]", -1, false, ""});
  wb.set_defined_names(std::move(names));
  TableMetadata table;
  table.id = 1;
  table.name = "T";
  table.display_name = "T";
  table.ref = "A1:B40";
  table.sheet_index = 1;
  table.header_row = true;
  for (const char* column : {"X", "Y"}) {
    TableColumn entry;
    entry.id = static_cast<std::uint32_t>(table.columns.size() + 1U);
    entry.name = column;
    table.columns.push_back(std::move(entry));
  }
  std::vector<TableMetadata> tables;
  tables.push_back(std::move(table));
  wb.set_tables(std::move(tables));
  for (const FormulaAt& formula : FormulasFor(f)) {
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    EXPECT_TRUE(a1::parse_a1_ref(formula.cell, &row, &col)) << formula.cell;
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(formula.sheet, row, col, formula.text))) << formula.text;
  }
  return wb;
}

StructuralEdit EditFor(const EditShape& shape) {
  StructuralEdit edit;
  edit.row_axis = shape.axis == Axis::kRow;
  edit.is_delete = shape.op == Op::kDelete;
  edit.count = 2U;
  // The block spans rows 4..13 and columns 2..5 (zero-based).
  switch (shape.position) {
    case Position::kBefore:
      edit.index = edit.row_axis ? 2U : 1U;
      break;
    case Position::kInside:
      edit.index = edit.row_axis ? 7U : 3U;
      break;
    case Position::kStraddle:
      edit.index = edit.row_axis ? 12U : 4U;
      edit.count = 3U;
      break;
    case Position::kAfter:
      edit.index = edit.row_axis ? 40U : 20U;
      break;
  }
  if (shape.extent == Extent::kBand) {
    edit.band = edit.row_axis ? Band{1U, 3U} : Band{2U, 7U};
  }
  return edit;
}

// Applies `edit` to sheet 0 of `wb` through the workbook; false when the workbook refuses it.
bool Apply(Workbook& wb, const StructuralEdit& edit) {
  const std::uint32_t last = edit.index + edit.count - 1U;
  if (!edit.band.has_value()) {
    if (edit.row_axis) {
      return static_cast<bool>(edit.is_delete ? wb.delete_rows(0U, edit.index, edit.count)
                                              : wb.insert_rows(0U, edit.index, edit.count));
    }
    return static_cast<bool>(edit.is_delete ? wb.delete_cols(0U, edit.index, edit.count)
                                            : wb.insert_cols(0U, edit.index, edit.count));
  }
  MergeRange range;
  CellShift shift = CellShift::kDown;
  if (edit.row_axis) {
    range = MergeRange{edit.index, edit.band->first, last, edit.band->last};
    shift = edit.is_delete ? CellShift::kUp : CellShift::kDown;
  } else {
    range = MergeRange{edit.band->first, edit.index, edit.band->last, last};
    shift = edit.is_delete ? CellShift::kLeft : CellShift::kRight;
  }
  return static_cast<bool>(edit.is_delete ? wb.delete_cells(0U, range, shift) : wb.insert_cells(0U, range, shift));
}

// The parsed formula of `cell`, from the cell's own tree or parsed into `arena`.
const parser::AstNode* FormulaAst(const Workbook& wb, CellNodeId cell, Arena& arena) {
  const Cell* stored = wb.sheet(cell.sheet_id).cell_at(cell.row, cell.col);
  if (stored == nullptr) {
    return nullptr;
  }
  if (stored->tree != nullptr) {
    return &stored->tree->root();
  }
  std::string_view text = stored->formula_text;
  if (!text.empty() && text.front() == '=') {
    text.remove_prefix(1U);
  }
  parser::Parser parser(text, arena);
  return parser.parse();
}

std::vector<CellNodeId> FormulaCells(const Workbook& wb) {
  std::vector<CellNodeId> out;
  for (std::size_t sheet = 0; sheet < wb.sheet_count(); ++sheet) {
    for (const CellAddress cell : wb.sheet(sheet).all_formula_cells()) {
      out.push_back(CellNodeId{static_cast<std::uint16_t>(sheet), cell.row, cell.col});
    }
  }
  return out;
}

std::string FormulaText(const Workbook& wb, CellNodeId cell) {
  const Cell* stored = wb.sheet(cell.sheet_id).cell_at(cell.row, cell.col);
  return stored == nullptr ? std::string() : stored->formula_text;
}

bool Relocate(const StructuralEdit& edit, std::uint16_t sheet_id, CellNodeId& cell) {
  return cell.sheet_id != sheet_id || shift_cell(edit, cell.row, cell.col);
}

// `range` as the re-key leaves it, or nullopt when the edit reshapes it.
std::optional<CellRangeDependency> MovedRange(const StructuralEdit& edit, const CellRangeDependency& range) {
  if (range.sheet_id != 0U) {
    return range;
  }
  const std::uint32_t axial_first = edit.row_axis ? range.row_first : range.col_first;
  const std::uint32_t axial_last = edit.row_axis ? range.row_last : range.col_last;
  const std::uint32_t perp_first = edit.row_axis ? range.col_first : range.row_first;
  const std::uint32_t perp_last = edit.row_axis ? range.col_last : range.row_last;
  if (axial_last < edit.index ||
      (edit.band.has_value() && (perp_last < edit.band->first || perp_first > edit.band->last))) {
    return range;
  }
  const bool whole_axis = axial_first == 0U && axial_last == a1::axis_extent(edit.row_axis) - 1U;
  const bool inside_band = !edit.band.has_value() || (edit.band->first <= perp_first && perp_last <= edit.band->last);
  if (whole_axis || !inside_band) {
    return range;
  }
  if (axial_first < edit.index) {
    return std::nullopt;
  }
  CellRangeDependency moved = range;
  if (!shift_cell(edit, moved.row_first, moved.col_first) || !shift_cell(edit, moved.row_last, moved.col_last)) {
    return std::nullopt;
  }
  return moved;
}

template <typename T, typename Less>
std::vector<T> SortedCopy(std::vector<T> values, Less less) {
  std::sort(values.begin(), values.end(), less);
  values.erase(std::unique(values.begin(), values.end()), values.end());
  return values;
}

// Whether `fresh` is `old` moved by the cell rule, ignoring the this-row flag's own effect.
bool MovesByCellRule(const StructuralEdit& edit, const ExtractedDeps& old, const ExtractedDeps& fresh) {
  std::vector<CellNodeId> cells;
  for (CellNodeId cell : old.cell_deps) {
    if (!Relocate(edit, 0U, cell)) {
      return false;
    }
    cells.push_back(cell);
  }
  std::vector<CellRangeDependency> ranges;
  for (const CellRangeDependency& range : old.range_deps) {
    const std::optional<CellRangeDependency> moved = MovedRange(edit, range);
    if (!moved) {
      return false;
    }
    ranges.push_back(*moved);
  }
  const auto range_less = [](const CellRangeDependency& a, const CellRangeDependency& b) {
    return std::make_tuple(a.sheet_id, a.row_first, a.col_first, a.row_last, a.col_last) <
           std::make_tuple(b.sheet_id, b.row_first, b.col_first, b.row_last, b.col_last);
  };
  const auto span_less = [](const ThreeDSheetSpanDependency& a, const ThreeDSheetSpanDependency& b) {
    return std::make_pair(a.sheet_first, a.sheet_last) < std::make_pair(b.sheet_first, b.sheet_last);
  };
  const auto name_less = [](const NameRefKey& a, const NameRefKey& b) {
    return std::make_pair(a.scope, a.name) < std::make_pair(b.scope, b.name);
  };
  const auto string_less = [](const std::string& a, const std::string& b) { return a < b; };
  return SortedCopy(cells, CellNodeIdOrder{}) == SortedCopy(fresh.cell_deps, CellNodeIdOrder{}) &&
         SortedCopy(ranges, range_less) == SortedCopy(fresh.range_deps, range_less) &&
         SortedCopy(old.three_d_spans, span_less) == SortedCopy(fresh.three_d_spans, span_less) &&
         old.is_volatile == fresh.is_volatile && old.has_dynamic_reference == fresh.has_dynamic_reference &&
         old.calls_external_name == fresh.calls_external_name && old.host_thread_affine == fresh.host_thread_affine &&
         SortedCopy(old.names, name_less) == SortedCopy(fresh.names, name_less) &&
         SortedCopy(old.tables, string_less) == SortedCopy(fresh.tables, string_less) &&
         old.reads_this_row == fresh.reads_this_row;
}

// Whether `node` holds a 3-D reference; every 3-D span in these workbooks covers the edited sheet.
bool HasThreeD(const parser::AstNode& node) {
  return node.kind() == parser::NodeKind::Ref3D ||
         parser::any_child_node(node, [](const parser::AstNode& child) { return HasThreeD(child); });
}

// The old keys the workbook's structural-edit caller registers again, built from the same public classifiers it
// uses: formulas whose references do not all translate (opaque ones included), plus the readers of reshaped names
// and tables, and the owners of 3-D spans over the edited sheet. Removed formulas are left out.
std::vector<CellNodeId> CallerReregisterSet(Workbook& wb, const StructuralEdit& edit) {
  std::vector<CellNodeId> out;
  for (const CellNodeId cell : FormulaCells(wb)) {
    CellNodeId moved = cell;
    if (!Relocate(edit, 0U, moved)) {
      continue;
    }
    Arena arena;
    const parser::AstNode* ast = FormulaAst(wb, cell, arena);
    if (ast == nullptr || HasThreeD(*ast) || !references_translate(*ast, cell.sheet_id, 0U, edit, wb)) {
      out.push_back(cell);
    }
  }
  std::vector<NameRefKey> names;
  for (const DefinedName& entry : wb.defined_names()) {
    Arena arena;
    std::string_view body = entry.formula;
    if (!body.empty() && body.front() == '=') {
      body.remove_prefix(1U);
    }
    const parser::AstNode* root = parse_name_body(body, arena);
    if (root != nullptr && !references_translate(*root, std::nullopt, 0U, edit, wb)) {
      names.push_back(NameRefKey{entry.local_sheet_id >= 0 ? entry.local_sheet_id : NameRefKey::kBookScope,
                                 name_record_key(entry.name)});
    }
  }
  std::vector<std::string> tables;
  for (const TableMetadata& table : wb.tables()) {
    if (table_reshaped(table, 0U, edit)) {
      tables.push_back(name_record_key(table.name));
    }
  }
  for (const CellNodeId reader : wb.recalc_engine().dependents_of_names(names)) {
    out.push_back(reader);
  }
  for (const CellNodeId reader : wb.recalc_engine().dependents_of_tables(tables)) {
    out.push_back(reader);
  }
  return SortedCopy(out, CellNodeIdOrder{});
}

std::string Describe(const EditShape& s) {
  static const char* const kPositions[] = {"before", "inside", "straddle", "after"};
  return std::string(s.op == Op::kInsert ? "insert " : "delete ") + (s.axis == Axis::kRow ? "rows " : "cols ") +
         (s.extent == Extent::kWhole ? "whole " : "band ") + kPositions[static_cast<int>(s.position)];
}

// Fills Sheet1 A1:G40 and Sheet2 A2:B40 with distinct numbers, leaving formula cells alone.
void SeedValues(Workbook& wb) {
  const auto seed = [&wb](std::size_t sheet, std::uint32_t rows, std::uint32_t first_row, std::uint32_t cols) {
    for (std::uint32_t row = first_row; row < rows; ++row) {
      for (std::uint32_t col = 0; col < cols; ++col) {
        const Cell* cell = wb.sheet(sheet).cell_at(row, col);
        if (cell == nullptr || cell->formula_text.empty()) {
          EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(sheet, row, col, Value::number(row * 10.0 + col + 1.0))));
        }
      }
    }
  };
  seed(0U, 40U, 0U, 7U);
  seed(1U, 40U, 1U, 2U);
}

// After the edit and the next recalc, every value equals a full recalc's, so a missed dirty mark fails as a value.
// RAND readers re-roll under the full recalc and are skipped.
void ExpectEditedValuesMatchFullRecalc(const StructuralEdit& edit, const Features& features) {
  Workbook wb = Build(features);
  SeedValues(wb);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(Apply(wb, edit));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  std::vector<std::tuple<std::size_t, std::uint32_t, std::uint32_t, Value>> incremental;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (const auto& [row, cells] : wb.sheet(s).rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.find("RAND(") == std::string::npos) {
          incremental.emplace_back(s, row, static_cast<std::uint32_t>(col), cell.cached_value);
        }
      }
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
  for (const auto& [s, row, col, value] : incremental) {
    const Cell* cell = wb.sheet(s).cell_at(row, col);
    ASSERT_NE(cell, nullptr);
    EXPECT_TRUE(cell->cached_value == value) << "sheet " << s << " row " << row << " col " << col;
  }
}

// Runs one case; returns false when the workbook refuses the edit.
bool CheckEquivalence(const EditShape& shape, const Features& features) {
  SCOPED_TRACE(Describe(shape));
  const StructuralEdit edit = EditFor(shape);
  Workbook before = Build(features);
  Workbook after = Build(features);
  if (!Apply(after, edit)) {
    return false;
  }

  RecalcEngine fresh;
  for (const CellNodeId cell : FormulaCells(after)) {
    Arena arena;
    const parser::AstNode* ast = FormulaAst(after, cell, arena);
    if (ast != nullptr) {
      fresh.register_formula(cell, *ast, after);
    }
  }

  const std::vector<CellNodeId> caller_set = CallerReregisterSet(before, edit);
  RecalcEngine& engine = before.recalc_engine();
  std::vector<CellNodeId> reregister;
  std::vector<CellNodeId> rewritten;
  for (const CellNodeId old_key : FormulaCells(before)) {
    CellNodeId new_key = old_key;
    if (!Relocate(edit, 0U, new_key)) {
      engine.unregister_formula(old_key);
      continue;
    }
    if (FormulaText(before, old_key) != FormulaText(after, new_key)) {
      rewritten.push_back(old_key);
    }
    Arena old_arena;
    Arena new_arena;
    const parser::AstNode* old_ast = FormulaAst(before, old_key, old_arena);
    const parser::AstNode* new_ast = FormulaAst(after, new_key, new_arena);
    if (old_ast == nullptr || new_ast == nullptr) {
      reregister.push_back(old_key);
      continue;
    }
    const ExtractedDeps old_deps = extract_deps(*old_ast, old_key, before);
    const ExtractedDeps new_deps = extract_deps(*new_ast, new_key, after);
    // A moved this-row reader is the engine's to return; the rest must match the cell rule.
    const bool engine_returns = old_deps.reads_this_row && new_key != old_key;
    if (!engine_returns && !MovesByCellRule(edit, old_deps, new_deps)) {
      reregister.push_back(old_key);
    }
  }
  const std::vector<CellNodeId> again = engine.rekey_for_structural_edit(0U, edit, reregister, rewritten);
  for (const CellNodeId cell : again) {
    Arena arena;
    const parser::AstNode* ast = FormulaAst(after, cell, arena);
    if (ast != nullptr) {
      engine.register_formula(cell, *ast, after);
    }
  }
  engine.finish_structural_edit(after);
  EXPECT_EQ(engine.structural_digest_for_testing(), fresh.structural_digest_for_testing());
  // The caller registers again at least every formula this extraction comparison requires.
  for (const CellNodeId cell : reregister) {
    EXPECT_TRUE(std::binary_search(caller_set.begin(), caller_set.end(), cell, CellNodeIdOrder{}))
        << "the caller misses " << cell.sheet_id << ":" << cell.row << ":" << cell.col;
  }
  // The workbook's own edit took the caller's path; its engine must match the fresh one too.
  EXPECT_EQ(after.recalc_engine().structural_digest_for_testing(), fresh.structural_digest_for_testing());
  ExpectEditedValuesMatchFullRecalc(edit, features);
  return true;
}

std::vector<EditShape> AllEditShapes() {
  std::vector<EditShape> out;
  for (const Op op : {Op::kInsert, Op::kDelete}) {
    for (const Axis axis : {Axis::kRow, Axis::kCol}) {
      for (const Extent extent : {Extent::kWhole, Extent::kBand}) {
        for (const Position position : {Position::kBefore, Position::kInside, Position::kStraddle, Position::kAfter}) {
          out.push_back(EditShape{op, axis, extent, position});
        }
      }
    }
  }
  return out;
}

TEST(StructuralRekeyEquivalence, EveryEditShapeWithEveryFeature) {
  std::size_t applied = 0U;
  for (const EditShape& shape : AllEditShapes()) {
    applied += CheckEquivalence(shape, Features{}) ? 1U : 0U;
  }
  EXPECT_GE(applied, AllEditShapes().size() / 2U) << "most edit shapes must reach the engine";
}

// Pairwise over the edit shape and the formula features (generated covering array).
TEST(StructuralRekeyEquivalence, PairwiseFeatureMatrix) {
  struct Row {
    EditShape shape;
    Features features;
  };
  constexpr Op I = Op::kInsert;
  constexpr Op D = Op::kDelete;
  constexpr Axis R = Axis::kRow;
  constexpr Axis C = Axis::kCol;
  constexpr Extent W = Extent::kWhole;
  constexpr Extent B = Extent::kBand;
  constexpr Position PB = Position::kBefore;
  constexpr Position PI = Position::kInside;
  constexpr Position PS = Position::kStraddle;
  constexpr Position PA = Position::kAfter;
  constexpr Names N0 = Names::kNone;
  constexpr Names NT = Names::kTranslated;
  constexpr Names NU = Names::kUnqualified;
  constexpr Names NC = Names::kChanged;
  constexpr Volatile V0 = Volatile::kNone;
  constexpr Volatile VR = Volatile::kRand;
  constexpr Volatile VI = Volatile::kIndirect;
  constexpr Volatile VO = Volatile::kOffset;
  constexpr Tables T0 = Tables::kNone;
  constexpr Tables TR = Tables::kThisRowCrossSheet;
  constexpr Tables TN = Tables::kViaName;
  const std::vector<Row> rows = {
      {{D, C, B, PS}, {false, NU, false, VI, true, T0, true}},
      {{I, R, W, PI}, {true, N0, true, V0, true, TR, false}},
      {{D, C, W, PS}, {true, NT, true, VO, false, TN, false}},
      {{I, R, W, PA}, {false, NC, true, VR, true, T0, true}},
      {{I, C, B, PB}, {true, NC, false, VR, false, TR, false}},
      {{D, R, W, PB}, {true, N0, false, VO, true, TN, true}},
      {{D, R, B, PA}, {true, NU, true, VI, false, TR, false}},
      {{I, C, B, PI}, {false, NT, false, V0, false, T0, true}},
      {{D, R, W, PS}, {false, N0, true, VR, false, T0, false}},
      {{I, C, W, PA}, {false, NT, false, VR, true, TN, true}},
      {{I, R, W, PB}, {true, NT, false, VI, false, TR, true}},
      {{I, R, B, PS}, {false, NU, true, VO, true, TR, true}},
      {{D, C, W, PI}, {true, NC, true, VI, true, TN, false}},
      {{D, R, W, PA}, {true, N0, true, VI, false, TR, false}},
      {{I, C, B, PB}, {false, N0, true, V0, false, TN, false}},
      {{D, C, W, PA}, {true, NU, true, V0, true, TN, false}},
      {{D, R, B, PS}, {false, N0, false, V0, true, TR, false}},
      {{D, C, W, PB}, {true, NU, true, V0, false, T0, true}},
      {{I, C, B, PS}, {false, N0, false, V0, true, TN, true}},
      {{I, C, W, PS}, {true, NU, true, VI, true, TR, false}},
      {{D, R, W, PI}, {true, NC, false, V0, false, TN, false}},
      {{I, C, B, PA}, {false, NC, false, VO, false, T0, false}},
      {{D, R, W, PI}, {true, NU, true, VR, true, TN, false}},
      {{D, R, B, PB}, {true, NC, true, VR, true, TN, false}},
      {{I, C, B, PI}, {false, N0, true, VO, true, T0, false}},
      {{I, C, B, PS}, {false, NC, false, VO, true, TN, false}},
      {{D, C, B, PI}, {false, NC, true, VR, false, TN, false}},
      {{D, R, B, PI}, {false, NT, true, VI, true, T0, false}},
  };
  for (const Row& row : rows) {
    (void)CheckEquivalence(row.shape, row.features);
  }
}

// ---------------------------------------------------------------------------------------------------------------------
// The workbook's structural-edit caller: readers that neither move nor are rewritten, whose inputs the edit changes
// through a translated table, a rewritten name or a learned dynamic read.

double Number(const Workbook& wb, std::size_t sheet, const char* a1) {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  EXPECT_TRUE(a1::parse_a1_ref(a1, &row, &col)) << a1;
  const Cell* cell = wb.sheet(sheet).cell_at(row, col);
  if (cell == nullptr || !cell->cached_value.is_number()) {
    ADD_FAILURE() << a1 << " holds no number";
    return -1.0;
  }
  return cell->cached_value.as_number();
}

CellNodeId Key(std::size_t sheet, const char* a1) {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  EXPECT_TRUE(a1::parse_a1_ref(a1, &row, &col)) << a1;
  return CellNodeId{static_cast<std::uint16_t>(sheet), row, col};
}

void Put(Workbook& wb, std::size_t sheet, const char* a1, const char* formula) {
  const CellNodeId key = Key(sheet, a1);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, key.row, key.col, formula))) << formula;
}

void PutNumber(Workbook& wb, std::size_t sheet, const char* a1, double value) {
  const CellNodeId key = Key(sheet, a1);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(sheet, key.row, key.col, Value::number(value)))) << a1;
}

// The digest of an engine that registers every formula of `wb` from scratch.
std::string FreshDigest(const Workbook& wb) {
  RecalcEngine fresh;
  for (const CellNodeId cell : FormulaCells(wb)) {
    Arena arena;
    const parser::AstNode* ast = FormulaAst(wb, cell, arena);
    if (ast != nullptr) {
      fresh.register_formula(cell, *ast, wb);
    }
  }
  return fresh.structural_digest_for_testing();
}

// Recalculates and prints the counters the edit's recalc spent, for the run report.
RecalcStats Recalc(Workbook& wb, const char* label) {
  const std::uint64_t visits_before = wb.recalc_engine().closure_visits();
  const Expected<RecalcStats, Error> stats = wb.recalc(default_registry());
  EXPECT_TRUE(static_cast<bool>(stats));
  const RecalcStats out = stats ? stats.value() : RecalcStats{};
  std::printf("[counters] %s cells_evaluated=%u closure_visits=%llu\n", label, out.cells_evaluated,
              static_cast<unsigned long long>(wb.recalc_engine().closure_visits() - visits_before));
  return out;
}

// Table1 on Sheet1 A1:B5 with columns Name and Amt; body rows 2..5 hold Amt 10, 20, 30, 40.
Workbook TableBook() {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A1:B5";
  table.sheet_index = 0;
  table.header_row = true;
  for (const char* column : {"Name", "Amt"}) {
    TableColumn entry;
    entry.id = static_cast<std::uint32_t>(table.columns.size() + 1U);
    entry.name = column;
    table.columns.push_back(std::move(entry));
  }
  std::vector<TableMetadata> tables;
  tables.push_back(std::move(table));
  wb.set_tables(std::move(tables));
  for (std::uint32_t i = 0; i < 4U; ++i) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, i + 1U, 1U, Value::number(10.0 * (i + 1U)))));
  }
  return wb;
}

TEST(StructuralEditCaller, UnmovedReaderOfTranslatedTableIsDirtied) {
  Workbook wb = TableBook();
  Put(wb, 1U, "A1", "=MIN(ROW(Table1[Amt]))");
  Recalc(wb, "translated_table.setup");
  EXPECT_EQ(Number(wb, 1U, "A1"), 2.0);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 2U)));
  EXPECT_EQ(wb.tables()[0].ref, "A3:B7");
  const RecalcStats stats = Recalc(wb, "translated_table.edit");
  EXPECT_EQ(Number(wb, 1U, "A1"), 4.0);
  EXPECT_GE(stats.cells_evaluated, 1U);
}

TEST(StructuralEditCaller, UnmovedReaderOfTranslatedTableThroughNameIsDirtied) {
  Workbook wb = TableBook();
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"TRate", "=Table1[Amt]", -1, false, ""});
  wb.set_defined_names(std::move(names));
  Put(wb, 1U, "A1", "=MIN(ROW(TRate))");
  Put(wb, 1U, "A2", "=SUM(TRate)");
  Recalc(wb, "translated_table_name.setup");
  EXPECT_EQ(Number(wb, 1U, "A1"), 2.0);
  EXPECT_EQ(Number(wb, 1U, "A2"), 100.0);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 2U)));
  const RecalcStats stats = Recalc(wb, "translated_table_name.edit");
  EXPECT_EQ(Number(wb, 1U, "A1"), 4.0);
  EXPECT_EQ(Number(wb, 1U, "A2"), 100.0);
  EXPECT_GE(stats.cells_evaluated, 1U);
  // The moved body still feeds the reader.
  PutNumber(wb, 0U, "B4", 1.0);
  Recalc(wb, "translated_table_name.input");
  EXPECT_EQ(Number(wb, 1U, "A2"), 91.0);
}

TEST(StructuralEditCaller, UnmovedReaderOfRewrittenDirectNameIsDirtied) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Rate", "=Sheet1!$C$5", -1, false, ""});
  wb.set_defined_names(std::move(names));
  PutNumber(wb, 0U, "C5", 3.0);
  Put(wb, 1U, "A1", "=ROW(Rate)");
  Put(wb, 1U, "A2", "=Rate*2");
  Recalc(wb, "direct_name.setup");
  EXPECT_EQ(Number(wb, 1U, "A1"), 5.0);
  EXPECT_EQ(Number(wb, 1U, "A2"), 6.0);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 2U)));
  EXPECT_EQ(wb.defined_names()[0].formula, "=Sheet1!$C$7");
  const RecalcStats stats = Recalc(wb, "direct_name.edit");
  EXPECT_EQ(Number(wb, 1U, "A1"), 7.0);
  EXPECT_EQ(Number(wb, 1U, "A2"), 6.0);
  EXPECT_GE(stats.cells_evaluated, 1U);
  PutNumber(wb, 0U, "C7", 4.0);
  Recalc(wb, "direct_name.input");
  EXPECT_EQ(Number(wb, 1U, "A2"), 8.0);
}

TEST(StructuralEditCaller, UnmovedReaderOfReshapedNameRegistersAgain) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Span", "=Sheet1!$C$5:$C$9", -1, false, ""});
  wb.set_defined_names(std::move(names));
  for (std::uint32_t i = 0; i < 5U; ++i) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U + i, 2U, Value::number(i + 1.0))));
  }
  Put(wb, 1U, "A1", "=SUM(Span)");
  Recalc(wb, "reshaped_name.setup");
  EXPECT_EQ(Number(wb, 1U, "A1"), 15.0);
  const CellNodeId reader = Key(1U, "A1");
  const std::vector<CellNodeId> readers =
      wb.recalc_engine().dependents_of_names({NameRefKey{NameRefKey::kBookScope, name_record_key("Span")}});
  EXPECT_NE(std::find(readers.begin(), readers.end(), reader), readers.end());

  // Rows 6..7 go: the name shrinks to C5:C7 and loses the values 2 and 3.
  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 5U, 2U)));
  EXPECT_EQ(wb.defined_names()[0].formula, "=Sheet1!$C$5:$C$7");
  EXPECT_EQ(wb.recalc_engine().structural_digest_for_testing(), FreshDigest(wb));
  const RecalcStats stats = Recalc(wb, "reshaped_name.edit");
  EXPECT_EQ(Number(wb, 1U, "A1"), 10.0);
  EXPECT_GE(stats.cells_evaluated, 1U);
  PutNumber(wb, 0U, "C7", 7.0);
  Recalc(wb, "reshaped_name.input");
  EXPECT_EQ(Number(wb, 1U, "A1"), 12.0);
}

TEST(StructuralEditCaller, LearnedEdgesDropOnNameRewriteAndAreLearnedAgain) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Rate", "=Sheet1!$C$5", -1, false, ""});
  wb.set_defined_names(std::move(names));
  PutNumber(wb, 0U, "C5", 1.0);
  PutNumber(wb, 0U, "F20", 5.0);
  // A dynamic read of a formula cell is learned as an edge.
  Put(wb, 0U, "E20", "=F20");
  Put(wb, 1U, "A1", "=INDIRECT(\"Sheet1!E\"&20)*2");
  Recalc(wb, "learned.setup");
  EXPECT_EQ(Number(wb, 1U, "A1"), 10.0);
  EXPECT_NE(wb.recalc_engine().structural_digest_for_testing().find(" learned"), std::string::npos);

  // The insert rewrites Rate, which drops every learned edge; E20 and F20 move to row 22.
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 2U)));
  EXPECT_EQ(wb.recalc_engine().structural_digest_for_testing().find(" learned"), std::string::npos);
  const RecalcStats stats = Recalc(wb, "learned.edit");
  EXPECT_EQ(Number(wb, 1U, "A1"), 0.0);
  EXPECT_GE(stats.cells_evaluated, 1U);
  Put(wb, 0U, "E20", "=F22");
  Recalc(wb, "learned.target");
  EXPECT_EQ(Number(wb, 1U, "A1"), 10.0);
  EXPECT_NE(wb.recalc_engine().structural_digest_for_testing().find(" learned"), std::string::npos);
  PutNumber(wb, 0U, "F22", 6.0);
  Recalc(wb, "learned.input");
  EXPECT_EQ(Number(wb, 1U, "A1"), 12.0);
}

TEST(StructuralEditCaller, SpillOnAnotherSheetSurvivesNameRewrite) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Rate", "=Sheet1!$C$5", -1, false, ""});
  wb.set_defined_names(std::move(names));
  PutNumber(wb, 0U, "C5", 4.0);
  Put(wb, 1U, "A1", "=SEQUENCE(3)*Rate");
  Put(wb, 1U, "C1", "=SUM(A1#)");
  Put(wb, 1U, "D1", "=A3");
  Recalc(wb, "spill_name.setup");
  EXPECT_EQ(Number(wb, 1U, "C1"), 24.0);
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 2U)));
  const RecalcStats stats = Recalc(wb, "spill_name.edit");
  EXPECT_EQ(stats.cycle_cells, 0U);
  EXPECT_EQ(Number(wb, 1U, "A1"), 4.0);
  EXPECT_EQ(Number(wb, 1U, "D1"), 12.0);
  EXPECT_EQ(Number(wb, 1U, "C1"), 24.0);
}

// The engine's digest without run-time edges (learned reads, spill footprints), which a fresh registration lacks.
std::string RegisteredDigest(const RecalcEngine& engine) {
  const std::string digest = engine.structural_digest_for_testing();
  std::string out;
  std::size_t at = 0U;
  while (at < digest.size()) {
    const std::size_t end = digest.find('\n', at);
    std::string line = digest.substr(at, end - at);
    at = end + 1U;
    if (line.rfind("edge ", 0U) == 0U) {
      for (const char* runtime : {" learned", " footprint"}) {
        const std::size_t pos = line.find(runtime);
        if (pos != std::string::npos) {
          line.erase(pos, std::string(runtime).size());
        }
      }
      if (line.find(" authored") == std::string::npos) {
        continue;
      }
    }
    out += line;
    out += '\n';
  }
  return out;
}

// After a seeded sequence of row/column inserts and deletes, whole and banded, on a book with cross-sheet readers,
// names, a table, spills, spill-bounded boxes and learned reads, each edit leaves the registered graph equal to a
// fresh registration of the edited book, and the next incremental recalc equals a full one.
TEST(StructuralRekeyEquivalence, SeededEditSequenceMatchesFreshRegistration) {
  Workbook wb = Build(Features{});
  // Spill-bounded boxes own learned reads; P8 moves and reads Sheet2, Sheet2!E4 reads a Sheet1 cell that moves.
  for (const auto& [sheet, cell, text] :
       {std::make_tuple(0U, "P5", "=SUM(N5#:O5)"), std::make_tuple(0U, "P6", "=LET(s,N5#,SUM(s:C9))"),
        std::make_tuple(0U, "P7", "=SUM(INDEX(L5#,2):E12)"), std::make_tuple(0U, "P8", "=Sheet2!B5*2"),
        std::make_tuple(1U, "E4", "=Sheet1!P8+Sheet1!D20")}) {
    std::uint32_t row = 0;
    std::uint32_t col = 0;
    ASSERT_TRUE(a1::parse_a1_ref(cell, &row, &col));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, row, col, text))) << text;
  }
  SeedValues(wb);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  std::uint32_t state = 20261221U;
  const auto next = [&state](std::uint32_t bound) {
    state = state * 1664525U + 1013904223U;
    return (state >> 8U) % bound;
  };
  std::size_t applied = 0U;
  for (int step = 0; step < 40; ++step) {
    StructuralEdit edit;
    edit.row_axis = next(2U) == 0U;
    edit.is_delete = next(2U) == 0U;
    edit.index = next(edit.row_axis ? 30U : 14U);
    edit.count = 1U + next(3U);
    if (next(3U) == 0U) {
      const std::uint32_t first = next(edit.row_axis ? 10U : 20U);
      edit.band = Band{first, first + next(6U)};
    }
    if (!Apply(wb, edit)) {
      continue;
    }
    ++applied;
    SCOPED_TRACE("step " + std::to_string(step) + (edit.is_delete ? " delete " : " insert ") +
                 (edit.row_axis ? "rows " : "cols ") + std::to_string(edit.index) + "+" + std::to_string(edit.count) +
                 (edit.band ? " band" : ""));
    // The sheet's formula index shifts with the edit instead of being rebuilt; it must list what a scan finds.
    for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
      std::vector<std::pair<std::uint32_t, std::uint32_t>> scanned;  // (col, row), the index's order
      for (const auto& [row, cells] : wb.sheet(s).rows()) {
        for (const auto& [col, cell] : cells) {
          if (!cell.formula_text.empty()) {
            scanned.emplace_back(static_cast<std::uint32_t>(col), row);
          }
        }
      }
      std::sort(scanned.begin(), scanned.end());
      std::vector<std::pair<std::uint32_t, std::uint32_t>> indexed;
      for (const CellAddress address : wb.sheet(s).all_formula_cells()) {
        indexed.emplace_back(address.col, address.row);
      }
      EXPECT_EQ(indexed, scanned) << "sheet " << s;
    }
    RecalcEngine fresh;
    for (const CellNodeId cell : FormulaCells(wb)) {
      Arena arena;
      const parser::AstNode* ast = FormulaAst(wb, cell, arena);
      if (ast != nullptr) {
        fresh.register_formula(cell, *ast, wb);
      }
    }
    EXPECT_EQ(RegisteredDigest(wb.recalc_engine()), RegisteredDigest(fresh));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    std::vector<std::tuple<std::size_t, std::uint32_t, std::uint32_t, Value>> incremental;
    for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
      for (const auto& [row, cells] : wb.sheet(s).rows()) {
        for (const auto& [col, cell] : cells) {
          incremental.emplace_back(s, row, static_cast<std::uint32_t>(col), cell.cached_value);
        }
      }
    }
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
    for (const auto& [s, row, col, value] : incremental) {
      const Cell* cell = wb.sheet(s).cell_at(row, col);
      ASSERT_NE(cell, nullptr);
      EXPECT_TRUE(cell->cached_value == value) << "sheet " << s << " row " << row << " col " << col;
    }
  }
  EXPECT_GE(applied, 20U) << "most edits must reach the engine";
}

}  // namespace
}  // namespace formulon::eval
