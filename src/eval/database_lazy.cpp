//
// Implementation of the database-aggregation lazy family. See
// `database_lazy.h` for the dispatch-table contract and per-function
// semantics.
//
// The twelve D-functions all share the same argument shape and record-
// matching logic. A record is a data row of `database` (rows `[1, rows)`
// — row 0 is the header row) that satisfies the compound criterion
// defined by the `criteria` range: ANY criteria row matches, and within
// a criteria row every non-blank header-matched predicate must match.
// Once a record is selected, the twelve impls differ only in how they
// reduce the field-column values.

#include "eval/database_lazy.h"

#include <algorithm>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/adhoc_eval.h"
#include "eval/builtin_names.h"
#include "eval/builtins/numeric_helpers.h"
#include "eval/coerce.h"
#include "eval/criteria.h"
#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/jp_fold.h"
#include "eval/lazy_impls.h"
#include "eval/name_env.h"
#include "eval/omitted_arg.h"
#include "eval/range_args.h"
#include "eval/scalar_args.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker/dispatch.h"
#include "excel_locale.h"
#include "numeric_aggregate_kernels.h"
#include "parser/ast.h"
#include "parser/ast_shift.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/case_map.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/subnormal_flush.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using builtins_detail::to_finite_value;

// ---------------------------------------------------------------------------
// Shared resolution helpers
// ---------------------------------------------------------------------------

// Resolves a range argument (database or criteria) to a flat row-major
// cell vector plus the (rows, cols) shape. Surfaces the same error codes
// as `resolve_range_arg`; additionally rejects empty rectangles with
// `#VALUE!` because neither a header-less database nor a header-less
// criteria table has defined semantics.
//
// Returns `true` on success. On failure writes the propagating error
// Value to `*out_err` and returns `false`. `*out_declared_rows` receives the
// rows the reference spans, which a whole column has more of than are read.
bool resolve_table_arg(const parser::AstNode& arg_node, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx, std::vector<Value>* out_cells, std::uint32_t* out_rows,
                       std::uint32_t* out_cols, std::uint32_t* out_declared_rows, Value* out_err) {
  auto resolved = resolve_range_arg(arg_node, arena, registry, ctx);
  if (!resolved) {
    *out_err = Value::error(resolved.error());
    return false;
  }
  auto& rr = resolved.value();
  *out_rows = rr.rows;
  *out_cols = rr.cols;
  *out_cells = std::move(rr.cells);
  std::uint32_t declared_cols = rr.declared_cols;
  *out_declared_rows = rr.declared_rows;
  (void)static_reference_shape(arg_node, ctx, out_declared_rows, &declared_cols);
  if ((*out_rows == 0U || *out_cols == 0U) && *out_declared_rows != 0U && declared_cols != 0U) {
    // A whole axis with nothing on it: one blank row.
    *out_rows = 1U;
    *out_cols = declared_cols;
    out_cells->assign(declared_cols, Value::blank());
  }
  if (*out_rows == 0U || *out_cols == 0U) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  return true;
}

// The database header row, text-coerced and folded; a header that cannot be
// coerced to text (Array / Ref / Lambda) never matches.
struct FoldedHeaders {
  std::vector<std::string> text;
  std::vector<bool> valid;
};

std::string fold_header_text(std::string_view text, bool jp_fold, bool fold_halfwidth_kana) {
  return case_map_to_upper(jp_fold ? fold_jp_text(text, /*fold_fullwidth_digits=*/true, fold_halfwidth_kana)
                                   : std::string(text));
}

FoldedHeaders fold_headers(const std::vector<Value>& db_cells, std::uint32_t db_cols, bool jp_fold,
                           bool fold_halfwidth_kana) {
  FoldedHeaders headers;
  headers.text.resize(db_cols);
  headers.valid.assign(db_cols, false);
  for (std::uint32_t c = 0; c < db_cols; ++c) {
    // Error / Blank / Bool / Number headers use the text coercion for an
    // Excel-visible rendering.
    auto coerced = coerce_to_text(db_cells[c]);
    if (coerced) {
      headers.text[c] = fold_header_text(coerced.value(), jp_fold, fold_halfwidth_kana);
      headers.valid[c] = true;
    }
  }
  return headers;
}

// The first column whose folded header equals `folded_needle`; the header count when none does.
std::uint32_t find_header_column(const std::string& folded_needle, const FoldedHeaders& headers) {
  for (std::uint32_t c = 0; c < headers.text.size(); ++c) {
    if (headers.valid[c] && headers.text[c] == folded_needle) {
      return c;
    }
  }
  return static_cast<std::uint32_t>(headers.text.size());
}

// Maps a `field` argument to a 0-indexed column index into `database`.
//
//  * Number: truncated toward zero -> 1-based column index. Must lie in
//    `[1, db_cols]`.
//  * Bool  : TRUE coerces to 1 (column A); FALSE coerces to 0 and is
//    rejected with `#VALUE!` (no zero-th column).
//  * Text  : case-insensitive equality against each header cell's
//    `coerce_to_text` rendering; first match wins.
//  * Blank / Error: rejected with `#VALUE!`, whatever the error (the caller
//    propagates an error computed in the argument itself).
//
// Returns `true` on success with the 0-indexed column written to
// `*out_col_index`. On failure writes the propagating error Value to
// `*out_err` and returns `false`.
bool resolve_field_column(const Value& field_value, const std::vector<Value>& db_cells, std::uint32_t db_cols,
                          ExcelProfile profile, std::uint32_t* out_col_index, Value* out_err) {
  if (field_value.is_number() || field_value.is_boolean()) {
    // Bool coerces to 0/1 just like Excel's other integer-index arguments
    // (CHOOSE, INDEX). FALSE -> 0 falls through the `< 1` check below and
    // is rejected with `#VALUE!`.
    const double raw = field_value.is_boolean() ? (field_value.as_boolean() ? 1.0 : 0.0) : field_value.as_number();
    // Excel snaps a near integer up, then truncates toward zero.
    const double snapped = snap_near_integer(raw);
    if (!std::isfinite(snapped)) {
      *out_err = Value::error(ErrorCode::Value);
      return false;
    }
    const double idx = std::trunc(snapped);
    if (idx < 1.0 || idx > static_cast<double>(db_cols)) {
      *out_err = Value::error(ErrorCode::Value);
      return false;
    }
    *out_col_index = static_cast<std::uint32_t>(idx - 1.0);
    return true;
  }
  if (field_value.is_text()) {
    // Mac Excel folds the field-argument text and database header text
    // through the full kana/width fold. Windows keeps the existing
    // comparison, so half-width and full-width kana remain distinct there.
    const bool jp_fold = width_folding(profile) == WidthFolding::kMac;
    const FoldedHeaders headers = fold_headers(db_cells, db_cols, jp_fold, /*fold_halfwidth_kana=*/true);
    const std::uint32_t c = find_header_column(fold_header_text(field_value.as_text(), jp_fold, true), headers);
    if (c != db_cols) {
      *out_col_index = c;
      return true;
    }
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  // Blank, Array, Ref, Lambda, etc.: Excel rejects as #VALUE!.
  *out_err = Value::error(ErrorCode::Value);
  return false;
}

// Finds the 0-indexed column whose header matches `header_needle` (a single
// criteria-header cell). Returns `db_cols` as a sentinel for "no match";
// callers treat that as a disjunct that cannot be satisfied.
std::uint32_t find_db_column(const Value& header_needle, const FoldedHeaders& headers, bool jp_fold,
                             bool fold_halfwidth_kana) {
  const std::uint32_t db_cols = static_cast<std::uint32_t>(headers.text.size());
  if (header_needle.is_blank()) {
    return db_cols;
  }
  auto needle_coerced = coerce_to_text(header_needle);
  if (!needle_coerced) {
    return db_cols;
  }
  return find_header_column(fold_header_text(needle_coerced.value(), jp_fold, fold_halfwidth_kana), headers);
}

// The resolved `database` and `criteria` tables of a D-function call, with the argument each was read from
// (`evaluated_reference_node`).
struct DTables {
  const parser::AstNode* db_arg = nullptr;
  const parser::AstNode* crit_arg = nullptr;
  std::vector<Value> db;
  std::uint32_t db_rows = 0;
  std::uint32_t db_cols = 0;
  std::uint32_t db_declared_rows = 0;  // More than `db_rows` when rows of a whole column were left unread.
  std::vector<Value> crit;
  std::uint32_t crit_rows = 0;
  std::uint32_t crit_cols = 0;
};

struct CompiledCriterionPredicate {
  std::uint32_t db_col = 0;
  ParsedCriterion criterion;
};

// A formula under a header naming no database column. It is written for the
// first record and tests record `n` with its relative rows moved `n` down and
// the header labels it names standing for that record's fields.
struct ComputedCriterion {
  const parser::AstNode* formula = nullptr;
  EvalContext ctx;
  // The database columns named by a header label in `formula`.
  std::vector<std::pair<std::string_view, std::uint32_t>> labels;
};

struct CompiledCriterionRow {
  bool impossible = false;
  std::vector<CompiledCriterionPredicate> predicates;
  std::vector<ComputedCriterion> computed;
};

// The cell at the top left of a table argument; a null `sheet` when the
// argument is no single area of this workbook.
struct TableAnchor {
  const Sheet* sheet = nullptr;
  std::uint32_t row = 0;
  std::uint32_t col = 0;
};

TableAnchor table_anchor(const parser::AstNode& arg, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  TableAnchor anchor;
  if (!is_reference_shape(arg) && !is_returned_reference(arg, ctx)) {
    return anchor;
  }
  const Value ref = eval_node_ref(arg, arena, registry, ctx.with_dynamic_read_callback(nullptr, nullptr));
  if (!ref.is_ref() || ref.as_ref().form != RefForm::kArea || ref.as_ref().book != 0U) {
    return anchor;
  }
  const RefArea& area = ref.as_ref().areas[0];
  if (area.sheet_first == RefArea::kHomeSheet) {
    anchor.sheet = ctx.current_sheet();
  } else if (ctx.workbook() != nullptr && area.sheet_first < ctx.workbook()->sheet_count()) {
    anchor.sheet = &ctx.workbook()->sheet(area.sheet_first);
  }
  anchor.row = area.row_first;
  anchor.col = area.col_first;
  return anchor;
}

// Whether `node` holds a reference that moves with the record yet lies beside
// the database columns. `sheet` is the sheet an unqualified reference reads.
bool moves_beside_database(const parser::AstNode& node, const Sheet* sheet, const TableAnchor& db,
                           std::uint32_t db_cols, const Workbook* workbook) {
  const auto sheet_of = [&](const parser::Reference& ref) {
    return ref.sheet.empty() || workbook == nullptr ? sheet : workbook->sheet_by_name(ref.sheet);
  };
  if (node.kind() == parser::NodeKind::Ref) {
    const parser::Reference& ref = node.as_ref();
    return !ref.row_abs && !ref.is_full_col &&
           (sheet_of(ref) != db.sheet || (!ref.is_full_row && (ref.col < db.col || ref.col - db.col >= db_cols)));
  }
  if (node.kind() == parser::NodeKind::RangeOp && node.as_range_operand(0).kind() == parser::NodeKind::Ref) {
    // The later corners of `Sheet2!A1:B2` are on the sheet of the first.
    sheet = sheet_of(node.as_range_operand(0).as_ref());
  }
  return parser::any_child_node(
      node, [&](const parser::AstNode& child) { return moves_beside_database(child, sheet, db, db_cols, workbook); });
}

// Notes the cells the references of a criterion that move with the record reach over records 1 to `last_shift` + 1.
void note_moving_reads(const parser::AstNode& node, const Sheet* sheet, std::uint32_t last_shift,
                       const EvalContext& ctx) {
  const auto note = [&](const parser::Reference& lhs, const parser::Reference& rhs) {
    const Sheet* target =
        lhs.sheet.empty() || ctx.workbook() == nullptr ? sheet : ctx.workbook()->sheet_by_name(lhs.sheet);
    if (target == nullptr || lhs.is_full_col || lhs.is_full_row || rhs.is_full_col || rhs.is_full_row ||
        (lhs.row_abs && rhs.row_abs)) {
      return;
    }
    const auto last_row = [last_shift](const parser::Reference& ref) {
      return std::min(ref.row + (ref.row_abs ? 0U : last_shift), Sheet::kMaxRows - 1U);
    };
    ctx.note_dynamic_read(target->name(),
                          DeclaredRect{std::min(lhs.row, rhs.row), std::max(last_row(lhs), last_row(rhs)),
                                       std::min(lhs.col, rhs.col), std::max(lhs.col, rhs.col)});
  };
  if (node.kind() == parser::NodeKind::Ref) {
    note(node.as_ref(), node.as_ref());
    return;
  }
  if (node.kind() == parser::NodeKind::RangeOp && node.as_range_arity() == 2U &&
      node.as_range_operand(0).kind() == parser::NodeKind::Ref &&
      node.as_range_operand(1).kind() == parser::NodeKind::Ref) {
    note(node.as_range_operand(0).as_ref(), node.as_range_operand(1).as_ref());
    return;
  }
  parser::any_child_node(node, [&](const parser::AstNode& child) {
    note_moving_reads(child, sheet, last_shift, ctx);
    return false;
  });
}

// Collects the header labels `node` names. A label hides a defined name of
// the same spelling.
void collect_labels(const parser::AstNode& node, const FoldedHeaders& headers, bool jp_fold, bool fold_halfwidth_kana,
                    std::uint32_t db_cols, ComputedCriterion* out) {
  if (node.kind() == parser::NodeKind::NameRef && node.as_name_sheet().empty()) {
    const std::uint32_t col = find_db_column(Value::text(node.as_name()), headers, jp_fold, fold_halfwidth_kana);
    if (col < db_cols) {
      out->labels.emplace_back(node.as_name(), col);
    }
  }
  parser::any_child_node(node, [&](const parser::AstNode& child) {
    collect_labels(child, headers, jp_fold, fold_halfwidth_kana, db_cols, out);
    return false;
  });
}

// Reads the formula stored at (row, col) of the criteria table into `*out`.
// Returns `false` for a constant cell or a formula that does not parse.
bool read_computed_criterion(const TableAnchor& anchor, std::uint32_t row, std::uint32_t col, Arena& arena,
                             const EvalContext& ctx, ComputedCriterion* out) {
  if (anchor.sheet == nullptr) {
    return false;
  }
  Sheet::CellRead read;
  anchor.sheet->read_formula_cell(anchor.row + row, anchor.col + col, read);
  if (!read.is_formula()) {
    return false;
  }
  out->formula = parse_formula_entry(arena.intern(strip_formula_prefix(read.formula_text())), arena);
  out->ctx = ctx.referenced_formula_context(*anchor.sheet, anchor.row + row, anchor.col + col,
                                            !read.dynamic_array() && read.array_block_rows() == 0U);
  return out->formula != nullptr;
}

// Resolves every used criteria header and parses each non-blank criterion
// once for this D-function evaluation. Under an unknown header a formula is a
// computed criterion and a constant holds for every record or for none; blank
// cells remain omitted predicates, so an all-blank row is the empty AND and
// matches every record.
std::vector<CompiledCriterionRow> compile_criteria(const DTables& t, Arena& arena, const FunctionRegistry& registry,
                                                   const EvalContext& ctx) {
  const std::vector<Value>& db_cells = t.db;
  const std::uint32_t db_cols = t.db_cols;
  const std::vector<Value>& crit_cells = t.crit;
  const std::uint32_t crit_rows = t.crit_rows;
  const std::uint32_t crit_cols = t.crit_cols;
  const ExcelProfile profile = ctx.excel_profile();
  std::vector<bool> used_columns(crit_cols, false);
  for (std::uint32_t r = 1; r < crit_rows; ++r) {
    for (std::uint32_t c = 0; c < crit_cols; ++c) {
      if (!crit_cells[(static_cast<std::size_t>(r) * crit_cols) + c].is_blank()) {
        used_columns[c] = true;
      }
    }
  }

  // Mac criteria-header matching follows the locale fact table: ja-JP keeps
  // half-width kana distinct, while en-US folds it with the other width and
  // kana variants. Windows keeps the existing comparison for both locales.
  const bool jp_fold = width_folding(profile) == WidthFolding::kMac;
  const bool fold_halfwidth_kana = jp_fold && !locale_facts(profile).criteria_header_keeps_halfwidth_kana;
  const FoldedHeaders headers = fold_headers(db_cells, db_cols, jp_fold, fold_halfwidth_kana);
  std::vector<std::uint32_t> db_column_for_criterion(crit_cols, db_cols);
  for (std::uint32_t c = 0; c < crit_cols; ++c) {
    if (used_columns[c]) {
      db_column_for_criterion[c] = find_db_column(crit_cells[c], headers, jp_fold, fold_halfwidth_kana);
    }
  }

  // `resolve_common` guarantees a header plus at least one criterion row.
  assert(crit_rows >= 2U);
  std::vector<CompiledCriterionRow> rows;
  rows.reserve(crit_rows - 1U);
  TableAnchor anchor;
  TableAnchor db_anchor;
  bool anchors_read = false;
  for (std::uint32_t r = 1; r < crit_rows; ++r) {
    CompiledCriterionRow row;
    for (std::uint32_t c = 0; c < crit_cols; ++c) {
      const Value& cell = crit_cells[(static_cast<std::size_t>(r) * crit_cols) + c];
      if (cell.is_blank()) {
        continue;
      }
      const std::uint32_t db_col = db_column_for_criterion[c];
      if (db_col == db_cols) {
        if (!anchors_read) {
          anchor = table_anchor(*t.crit_arg, arena, registry, ctx);
          db_anchor = table_anchor(*t.db_arg, arena, registry, ctx);
          anchors_read = true;
        }
        ComputedCriterion computed;
        if (!read_computed_criterion(anchor, r, c, arena, ctx, &computed)) {
          if (coerce_cf_predicate(cell)) {
            continue;
          }
          row.impossible = true;
          break;
        }
        if (db_anchor.sheet != nullptr &&
            moves_beside_database(*computed.formula, anchor.sheet, db_anchor, db_cols, ctx.workbook())) {
          row.impossible = true;
          break;
        }
        note_moving_reads(*computed.formula, anchor.sheet, t.db_rows - std::min(t.db_rows, 2U), ctx);
        collect_labels(*computed.formula, headers, jp_fold, fold_halfwidth_kana, db_cols, &computed);
        row.computed.push_back(std::move(computed));
        continue;
      }
      row.predicates.push_back({db_col, parse_criterion_dfunc(cell)});
    }
    rows.push_back(std::move(row));
  }
  return rows;
}

// Returns `true` iff database row `r` satisfies at least one precompiled
// OR row. Within a row every stored predicate must match; an empty
// predicate list is an all-blank criterion row and matches every record.
bool record_matches(std::uint32_t r, const std::vector<Value>& db_cells, std::uint32_t db_cols,
                    const std::vector<CompiledCriterionRow>& criteria, Arena& arena, const FunctionRegistry& registry,
                    ExcelProfile profile) {
  for (const CompiledCriterionRow& row : criteria) {
    if (row.impossible) {
      continue;
    }
    bool matches_row = true;
    for (const CompiledCriterionPredicate& predicate : row.predicates) {
      const Value& db_cell = db_cells[(static_cast<std::size_t>(r) * db_cols) + predicate.db_col];
      if (!matches_criterion(db_cell, predicate.criterion, profile)) {
        matches_row = false;
        break;
      }
    }
    for (std::size_t i = 0; matches_row && i < row.computed.size(); ++i) {
      const ComputedCriterion& computed = row.computed[i];
      const parser::AstNode* formula =
          parser::shift_relative_refs(*computed.formula, arena, static_cast<std::int32_t>(r - 1U), 0);
      NameEnv fields;
      for (const auto& [label, col] : computed.labels) {
        fields = fields.extend(label, db_cells[(static_cast<std::size_t>(r) * db_cols) + col], arena);
      }
      matches_row = formula != nullptr && coerce_cf_predicate(evaluate_first_element(
                                              *formula, arena, registry, computed.ctx.with_name_env(&fields)));
    }
    if (matches_row) {
      return true;
    }
  }
  return false;
}

// Resolves `database` (a header row with room for a record beneath it) into
// `*out`. Returns `false` with the error in `*out_err`.
bool resolve_database(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, DTables* out, Value* out_err) {
  if (call.as_call_arity() != 3U) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  out->db_arg = &evaluated_reference_node(call.as_call_arg(0), arena, registry, ctx);
  if (!resolve_table_arg(*out->db_arg, arena, registry, ctx, &out->db, &out->db_rows, &out->db_cols,
                         &out->db_declared_rows, out_err)) {
    return false;
  }
  // A whole column holding its headers alone is a database without records.
  if (std::max(out->db_rows, out->db_declared_rows) < 2U) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  return true;
}

// Resolves `criteria` (at least one criterion row beneath its headers) into
// `*out`. Returns `false` with the error in `*out_err`.
bool resolve_criteria(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, DTables* out, Value* out_err) {
  std::uint32_t declared_rows = 0;
  out->crit_arg = &evaluated_reference_node(call.as_call_arg(2), arena, registry, ctx);
  if (!resolve_table_arg(*out->crit_arg, arena, registry, ctx, &out->crit, &out->crit_rows, &out->crit_cols,
                         &declared_rows, out_err)) {
    return false;
  }
  // The rows of a whole column past the last one read are blank criterion rows; one stands for all of them.
  if (declared_rows > out->crit_rows) {
    ++out->crit_rows;
    out->crit.resize(static_cast<std::size_t>(out->crit_rows) * out->crit_cols, Value::blank());
  }
  if (out->crit_rows < 2U) {
    *out_err = Value::error(ErrorCode::Value);
    return false;
  }
  return true;
}

// Ends a database read from a sheet at the last used row of that sheet, whichever column it is used in. A row can be
// used without content (`last_row_used_without_content`).
void end_database_at_used_rows(DTables* t, Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  const TableAnchor anchor = table_anchor(*t->db_arg, arena, registry, ctx);
  if (anchor.sheet == nullptr) {
    return;
  }
  const auto used = ctx.populated_extent(*anchor.sheet, anchor.row, 0U, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U);
  const std::uint32_t blank_row = anchor.sheet->last_row_used_without_content().value_or(0U);
  const std::uint32_t used_rows = std::max({anchor.row, used ? used->last_row : 0U, blank_row}) - anchor.row + 1U;
  t->db_rows = std::min(std::max(t->db_rows, t->db_declared_rows), used_rows);
  t->db.resize(static_cast<std::size_t>(t->db_rows) * t->db_cols, Value::blank());
}

// The `field` argument's value, with `*from_reference` telling whether it was
// read through a reference (a cell, or a reference-returning call or name).
// A multi-cell reference is `#VALUE!`; an array value lifts the call.
Value field_arg_value(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx, bool* from_reference) {
  const parser::AstNode& given = evaluated_reference_node(call.as_call_arg(1), arena, registry, ctx);
  const parser::AstNode* ref = resolve_binding_reference(given, arena, registry, ctx);
  *from_reference = ref != nullptr;
  const parser::AstNode& field_node = ref != nullptr ? *ref : given;
  if (field_node.kind() == parser::NodeKind::RangeOp) {
    const parser::AstNode& lhs = field_node.as_range_operand(0);
    const parser::AstNode& rhs = field_node.as_range_operand(1);
    if (field_node.as_range_arity() == 2U && lhs.kind() == parser::NodeKind::Ref &&
        rhs.kind() == parser::NodeKind::Ref) {
      const auto& lhs_ref = lhs.as_ref();
      const auto& rhs_ref = rhs.as_ref();
      if (lhs_ref.row != rhs_ref.row || lhs_ref.col != rhs_ref.col) {
        return Value::error(ErrorCode::Value);
      }
    }
  }
  const Value v = eval_node(field_node, arena, registry, ctx);
  if (v.is_array() && (ref != nullptr || is_reference_shape(field_node))) {
    return Value::error(ErrorCode::Value);
  }
  return v;
}

// The database rows of every matching record, in record order.
std::vector<std::uint32_t> matching_records(const DTables& t, const std::vector<CompiledCriterionRow>& criteria,
                                            Arena& arena, const FunctionRegistry& registry, const EvalContext& ctx) {
  std::vector<std::uint32_t> out;
  for (std::uint32_t r = 1; r < t.db_rows; ++r) {
    if (record_matches(r, t.db, t.db_cols, criteria, arena, registry, ctx.excel_profile())) {
      out.push_back(r);
    }
  }
  return out;
}

// The cells of column `field_col` in `records`.
std::vector<Value> field_values(const DTables& t, const std::vector<std::uint32_t>& records, std::uint32_t field_col) {
  std::vector<Value> out;
  out.reserve(records.size());
  for (const std::uint32_t r : records) {
    out.push_back(t.db[(static_cast<std::size_t>(r) * t.db_cols) + field_col]);
  }
  return out;
}

// The reduction a D-function applies to the field values of its matching
// records.
using FieldReduce = Value (*)(const std::vector<Value>& vals);

// Runs the argument shape every D-function shares — `database`, `field`,
// `criteria` — and reduces the field values of the matching records. An
// array `field` lifts the call element by element. With `counts_records`, an
// omitted `field` slot counts the matching records themselves.
Value eval_dfunction(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx, FieldReduce reduce, bool counts_records = false) {
  DTables t;
  Value err = Value::blank();
  if (!resolve_database(call, arena, registry, ctx, &t, &err)) {
    return err;
  }
  if (counts_records && is_omitted_arg(call.as_call_arg(1))) {
    if (!resolve_criteria(call, arena, registry, ctx, &t, &err)) {
      return err;
    }
    end_database_at_used_rows(&t, arena, registry, ctx);
    const std::vector<CompiledCriterionRow> criteria = compile_criteria(t, arena, registry, ctx);
    return Value::number(static_cast<double>(matching_records(t, criteria, arena, registry, ctx).size()));
  }
  bool field_from_reference = false;
  const Value field = field_arg_value(call, arena, registry, ctx, &field_from_reference);
  // An error computed in the argument propagates; one read from a cell is
  // #VALUE! (resolve_field_column).
  if (field.is_error() && !field_from_reference) {
    return field;
  }
  const ExcelProfile profile = ctx.excel_profile();
  std::uint32_t field_col = 0;
  if (!field.is_array() && !resolve_field_column(field, t.db, t.db_cols, profile, &field_col, &err)) {
    return err;
  }
  if (!resolve_criteria(call, arena, registry, ctx, &t, &err)) {
    return err;
  }
  const std::vector<CompiledCriterionRow> criteria = compile_criteria(t, arena, registry, ctx);
  std::vector<std::uint32_t> records = matching_records(t, criteria, arena, registry, ctx);
  if (!field.is_array()) {
    return reduce(field_values(t, records, field_col));
  }
  // A criterion formula may call RAND, whose picks Excel draws again for each field.
  const bool match_each_field = std::any_of(criteria.begin(), criteria.end(),
                                            [](const CompiledCriterionRow& row) { return !row.computed.empty(); });
  bool first_field = true;
  return lift_over_array_args(&field, 1U, arena, [&](const Value* args, std::uint32_t) {
    std::uint32_t col = 0;
    Value col_err = Value::blank();
    if (!resolve_field_column(args[0], t.db, t.db_cols, profile, &col, &col_err)) {
      return col_err;
    }
    if (match_each_field && !first_field) {
      records = matching_records(t, criteria, arena, registry, ctx);
    }
    first_field = false;
    return reduce(field_values(t, records, col));
  });
}

// The numbers among the matched field values; text, Booleans and blanks are
// skipped as a range aggregate skips them. Returns `false` with the first
// error value in `*out_err`.
bool matching_numbers(const std::vector<Value>& vals, std::vector<double>* out, Value* out_err) {
  out->reserve(vals.size());
  for (const Value& v : vals) {
    if (v.is_error()) {
      *out_err = v;
      return false;
    }
    if (v.kind() != ValueKind::Number) {
      continue;
    }
    const double d = v.as_number();
    if (std::isfinite(d)) {
      out->push_back(d);
    }
  }
  return true;
}

// Sums the matched numbers left to right, which is the order Excel
// accumulates a range in.
double sum_of(const std::vector<double>& nums) {
  double sum = 0.0;
  for (double x : nums) {
    sum += x;
  }
  return sum;
}

// The matched numbers handed to `reduce`, or the first matched error.
Value with_numbers(const std::vector<Value>& vals, Value (*reduce)(const std::vector<double>& nums)) {
  std::vector<double> nums;
  Value err = Value::blank();
  if (!matching_numbers(vals, &nums, &err)) {
    return err;
  }
  return reduce(nums);
}

Value reduce_sum(const std::vector<Value>& vals) {
  return with_numbers(vals, [](const std::vector<double>& nums) { return to_finite_value(sum_of(nums)); });
}

// DCOUNT counts the numbers and skips everything else, errors included.
Value reduce_count(const std::vector<Value>& vals) {
  double count = 0.0;
  for (const Value& v : vals) {
    if (v.kind() == ValueKind::Number && std::isfinite(v.as_number())) {
      count += 1.0;
    }
  }
  return Value::number(count);
}

// DCOUNTA counts every non-blank value, errors included.
Value reduce_counta(const std::vector<Value>& vals) {
  double count = 0.0;
  for (const Value& v : vals) {
    if (!v.is_blank()) {
      count += 1.0;
    }
  }
  return Value::number(count);
}

Value reduce_average(const std::vector<Value>& vals) {
  return with_numbers(vals, [](const std::vector<double>& nums) {
    if (nums.empty()) {
      return Value::error(ErrorCode::Div0);
    }
    // Unlike AVERAGE the sum keeps its residue, but the quotient flushes a subnormal.
    return to_finite_value(flush_subnormal(sum_of(nums) / static_cast<double>(nums.size())));
  });
}

// DMAX and DMIN differ only in which way the comparison runs; an empty
// match set is 0 for both, as it is for the range-aware MAX / MIN.
template <bool kWantMax>
Value reduce_extremum(const std::vector<Value>& vals) {
  return with_numbers(vals, [](const std::vector<double>& nums) {
    return numeric_aggregate_kernels::value_from_kernel_result(kWantMax ? numeric_aggregate_kernels::run_max(nums)
                                                                        : numeric_aggregate_kernels::run_min(nums));
  });
}

Value reduce_product(const std::vector<Value>& vals) {
  return with_numbers(vals, [](const std::vector<double>& nums) {
    return numeric_aggregate_kernels::value_from_kernel_result(numeric_aggregate_kernels::run_product(nums));
  });
}

// Variance driver shared by DVAR / DVARP / DSTDEV / DSTDEVP. `kSample`
// selects the unbiased estimator (divisor `n - 1`, needs `n >= 2`),
// otherwise the population one (divisor `n`, needs `n >= 1`).
template <bool kSample, bool kStddev>
Value reduce_variance(const std::vector<Value>& vals) {
  return with_numbers(vals, [](const std::vector<double>& nums) {
    return numeric_aggregate_kernels::value_from_kernel_result(
        kStddev ? numeric_aggregate_kernels::run_stdev(nums, kSample)
                : numeric_aggregate_kernels::run_variance(nums, kSample));
  });
}

Value reduce_get(const std::vector<Value>& vals) {
  // A matching record whose field is blank counts as no match.
  const Value* found = nullptr;
  for (const Value& v : vals) {
    if (v.is_blank()) {
      continue;
    }
    if (found != nullptr) {
      return Value::error(ErrorCode::Num);
    }
    found = &v;
  }
  return found != nullptr ? *found : Value::error(ErrorCode::Value);
}

}  // namespace

// ---------------------------------------------------------------------------
// Public impls
// ---------------------------------------------------------------------------

Value eval_dsum_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_sum);
}

Value eval_dcount_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_count, /*counts_records=*/true);
}

Value eval_dcounta_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_counta, /*counts_records=*/true);
}

Value eval_daverage_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_average);
}

Value eval_dmax_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_extremum<true>);
}

Value eval_dmin_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_extremum<false>);
}

Value eval_dproduct_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                         const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_product);
}

Value eval_dstdev_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                       const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_variance<true, true>);
}

Value eval_dstdevp_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                        const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_variance<false, true>);
}

Value eval_dvar_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_variance<true, false>);
}

Value eval_dvarp_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                      const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_variance<false, false>);
}

Value eval_dget_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                     const EvalContext& ctx) {
  return eval_dfunction(call, arena, registry, ctx, reduce_get);
}

}  // namespace eval
}  // namespace formulon
