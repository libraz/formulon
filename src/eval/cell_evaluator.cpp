//
// Implementation of `evaluate_cell_for_recalc`. See `cell_evaluator.h`
// for the contract and the rationale for centralising this logic.

#include "eval/cell_evaluator.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/array_alloc.h"
#include "eval/builtin_names.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/dynamic_read_log.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_tokens.h"
#include "eval/iterative_solver.h"
#include "eval/recalc_engine.h"
#include "eval/spill_committer.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker/broadcast.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

namespace {

// Fills a legacy array formula's `rows` x `cols` block from `result` by
// Excel's array fill rule: a scalar or a one-cell axis repeats across the
// block, and a position the result cannot supply is #N/A.
Value fit_array_block(const Value& result, std::uint32_t rows, std::uint32_t cols, Arena& arena) {
  Value scalar_slot = Value::blank();
  const ArrayView view = as_array_view(result, &scalar_slot);
  Value* buf = nullptr;
  ArrayValue* out = allocate_array_value(rows, cols, arena, buf);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  std::size_t i = 0;
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c, ++i) {
      const Value* cell = broadcast_cell(view, r, c);
      buf[i] = cell != nullptr ? *cell : Value::error(ErrorCode::NA);
    }
  }
  return Value::array(out);
}

// True when `cell` caches a `#VALUE!` that carries a rich detail.
bool holds_rich_value_error(const Workbook& workbook, CellNodeId cell) {
  if (cell.sheet_id >= workbook.sheet_count()) {
    return false;
  }
  const Sheet& sheet = workbook.sheet(cell.sheet_id);
  const std::optional<CellErrorDetail> detail = sheet.error_detail_at(cell.row, cell.col);
  if (!detail.has_value() || detail->code != ErrorCode::Value) {
    return false;
  }
  const Value cached = sheet.resolve_cell_value(cell.row, cell.col);
  return cached.is_error() && cached.as_error() == ErrorCode::Value;
}

// True when the references `node` makes statically reach a cell holding a rich `#VALUE!`.
bool references_rich_value_error(const Workbook& workbook, CellNodeId formula_cell, const parser::AstNode& node) {
  const ExtractedDeps deps = extract_deps(node, formula_cell, workbook);
  for (const CellNodeId cell : deps.cell_deps) {
    if (cell != formula_cell && holds_rich_value_error(workbook, cell)) {
      return true;
    }
  }
  for (const CellRangeDependency& range : deps.range_deps) {
    if (range.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    for (const auto& [address, detail] : workbook.sheet(range.sheet_id).error_details()) {
      const CellNodeId cell{range.sheet_id, address.row, address.col};
      if (detail.code == ErrorCode::Value && cell != formula_cell && range.contains(cell) &&
          holds_rich_value_error(workbook, cell)) {
        return true;
      }
    }
  }
  return false;
}

// True when `node` names one of `params`.
bool mentions_param(const parser::AstNode& node, const std::vector<std::string_view>& params) {
  if (node.kind() == parser::NodeKind::NameRef) {
    for (const std::string_view param : params) {
      if (strings::case_insensitive_eq(node.as_name(), param)) {
        return true;
      }
    }
    return false;
  }
  return parser::any_child_node(node, [&](const parser::AstNode& child) { return mentions_param(child, params); });
}

// A `#VALUE!` that arrived from a precedent holding a rich one, shaped by the
// formula's root: an operator by its Ptg id, a function by its name and the
// first argument that reads such a precedent, anything else as propagated. A
// called LAMBDA is shaped by its body, whose parameters stand for the call's
// arguments.
CellErrorDetail propagated_value_detail(const Workbook& workbook, const FunctionRegistry& registry,
                                        CellNodeId formula_cell, const parser::AstNode& root) {
  CellErrorDetail detail{ErrorCode::Value, CellErrorDetail::Shape::kPropagated, 0U, 0U};
  const parser::AstNode* shaped = &root;
  std::vector<std::string_view> rich_params;
  if (root.kind() == parser::NodeKind::LambdaCall) {
    const parser::AstNode& callee = root.as_lambda_call_callee();
    if (callee.kind() != parser::NodeKind::Lambda) {
      return detail;
    }
    const std::uint32_t bound = std::min(root.as_lambda_call_arity(), callee.as_lambda_param_count());
    for (std::uint32_t i = 0; i < bound; ++i) {
      if (references_rich_value_error(workbook, formula_cell, root.as_lambda_call_arg(i))) {
        rich_params.push_back(callee.as_lambda_param(i));
      }
    }
    shaped = &callee.as_lambda_body();
  }
  if (shaped->kind() == parser::NodeKind::BinaryOp) {
    detail.shape = CellErrorDetail::Shape::kPropagatedPtg;
    detail.root_binop = static_cast<std::uint8_t>(shaped->as_binary_op(shaped->as_binary_arity() - 2U)) + 1U;
    return detail;
  }
  if (shaped->kind() != parser::NodeKind::Call) {
    return detail;
  }
  std::string_view name = find_lazy_canonical_name(shaped->as_call_name());
  if (name.empty()) {
    const FunctionDef* def = registry.lookup(shaped->as_call_name());
    name = def != nullptr ? def->canonical_name : std::string_view();
  }
  if (name.empty()) {
    return detail;
  }
  detail.shape = CellErrorDetail::Shape::kPropagatedIftab;
  detail.root_function = name;
  const std::uint32_t arity = std::min<std::uint32_t>(shaped->as_call_arity(), UINT8_MAX);
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = shaped->as_call_arg(i);
    if ((!rich_params.empty() && mentions_param(arg, rich_params)) ||
        references_rich_value_error(workbook, formula_cell, arg)) {
      detail.root_argpos = static_cast<std::uint8_t>(i + 1U);
      break;
    }
  }
  return detail;
}

// The detail of a `#VALUE!` with no origin of its own, or nullopt when no
// precedent holds a rich one.
std::optional<CellErrorDetail> received_value_detail(const Workbook& workbook, const FunctionRegistry& registry,
                                                     const Sheet& sheet, std::uint32_t row, std::uint32_t col,
                                                     const parser::AstNode& root) {
  const std::size_t sheet_index = workbook.sheet_index_by_name(sheet.name());
  if (sheet_index >= workbook.sheet_count()) {
    return std::nullopt;
  }
  const CellNodeId cell{static_cast<std::uint16_t>(sheet_index), row, col};
  bool received = false;
  for (const CellNodeId precedent : workbook.recalc_engine().dep_graph().dependencies_of_ref(cell)) {
    if (precedent != cell && holds_rich_value_error(workbook, precedent)) {
      received = true;
      break;
    }
  }
  if (!received && !references_rich_value_error(workbook, cell, root)) {
    return std::nullopt;
  }
  return propagated_value_detail(workbook, registry, cell, root);
}

// The detail `value` is saved with, from the origin slot of its evaluation.
// A `#SPILL!` refused at this anchor carries its footprint instead, and a
// committed spill whose elements carry a measured origin records it for them.
CellResult classify_cell_result(const Workbook& workbook, const FunctionRegistry& registry, const Sheet& sheet,
                                std::uint32_t row, std::uint32_t col, const parser::AstNode* root, Value value) {
  CellResult result;
  result.value = value;
  const ErrorOrigin origin = error_origin();
  if (origin == ErrorOrigin::kMeasured && sheet.spill_region_at_anchor(row, col) != nullptr) {
    CellErrorDetail detail = noted_error_detail();
    detail.elements = true;
    result.detail = detail;
    result.clear = false;
    return result;
  }
  if (!value.is_error()) {
    return result;
  }
  const ErrorCode code = value.as_error();
  const bool measured = origin == ErrorOrigin::kMeasured && noted_error_detail().code == code;
  if (code == ErrorCode::Spill) {
    if (!sheet.blocked_spill_footprint_at(row, col).has_value()) {
      result.detail = CellErrorDetail{ErrorCode::Spill, CellErrorDetail::Shape::kPropagated, 0U, 0U};
    }
  } else if (code == ErrorCode::Calc) {
    if (measured) {
      result.detail = noted_error_detail();
    } else if (origin != ErrorOrigin::kUnknown) {
      result.detail = CellErrorDetail{ErrorCode::Calc, CellErrorDetail::Shape::kPropagated, 0U, 0U};
    }
  } else if (code == ErrorCode::Value) {
    if (measured) {
      result.detail = noted_error_detail();
    } else if (origin == ErrorOrigin::kNone && root != nullptr) {
      result.detail = received_value_detail(workbook, registry, sheet, row, col, *root);
    }
  }
  result.clear = !result.detail.has_value();
  return result;
}

class ComponentReadRecorder {
 public:
  ComponentReadRecorder(const Workbook& workbook, const std::vector<CellNodeId>& cells)
      : workbook_(workbook), cells_(cells) {
    trace_.local_reads.resize(cells.size());
    trace_.regions.resize(cells.size());
    for (std::size_t i = 0; i < cells_.size(); ++i) {
      const CellNodeId cell = cells_[i];
      positions_.emplace(cell, i);
      if (cell.sheet_id < workbook_.sheet_count()) {
        observer_.observe_reads_of(&workbook_.sheet(cell.sheet_id), cell.row, cell.col, i);
      }
    }
  }

  Value evaluate(std::size_t index, CyclicComponentEvaluator& evaluator) {
    if (index >= cells_.size()) {
      return Value::blank();
    }
    observer_.clear_observed_reads();
    const Value value = evaluator.evaluate(cells_[index], &observer_);
    trace_.local_reads[index] = observer_.observed_reads();
    trace_.regions[index] = observer_.observed_ranges();
    return value;
  }

  Value evaluate(CellNodeId cell, CyclicComponentEvaluator& evaluator) {
    const auto found = positions_.find(cell);
    if (found == positions_.end()) {
      return evaluator.evaluate(cell, nullptr);
    }
    return evaluate(found->second, evaluator);
  }

  const CycleReadTrace& trace() const noexcept { return trace_; }
  CycleReadTrace take_trace() noexcept { return std::move(trace_); }

 private:
  const Workbook& workbook_;
  const std::vector<CellNodeId>& cells_;
  EvalState observer_;
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> positions_;
  CycleReadTrace trace_;
};

}  // namespace

std::vector<CellNodeId> CycleReadTrace::readers(const RecalcEngine& engine, const Workbook& workbook,
                                                const std::vector<CellNodeId>& cells,
                                                const std::vector<CellNodeId>& members) const {
  const std::size_t count = cells.size();
  std::unordered_set<CellNodeId, CellNodeIdHash> member_set(members.begin(), members.end());
  std::vector<bool> is_member(count, false);
  std::vector<bool> is_reader(count, false);
  std::vector<std::vector<std::size_t>> readers_by_input(count);
  std::vector<std::size_t> pending;

  for (std::size_t i = 0; i < count; ++i) {
    is_member[i] = member_set.count(cells[i]) != 0U;
  }
  for (std::size_t i = 0; i < count; ++i) {
    if (is_member[i]) {
      continue;
    }
    if (i < local_reads.size()) {
      for (const std::size_t read : local_reads[i]) {
        if (read >= count) {
          continue;
        }
        if (is_member[read]) {
          if (!is_reader[i]) {
            is_reader[i] = true;
            pending.push_back(i);
          }
        } else {
          readers_by_input[read].push_back(i);
        }
      }
    }
    if (i < regions.size()) {
      for (const ObservedReadRegion& region : regions[i]) {
        if (region.sheet_id >= workbook.sheet_count()) {
          continue;
        }
        if (engine.cycle_hit_in_range_locked(region.sheet_id, region.rect)) {
          if (!is_reader[i]) {
            is_reader[i] = true;
            pending.push_back(i);
          }
          break;
        }
      }
    }
  }

  for (std::size_t head = 0; head < pending.size(); ++head) {
    for (const std::size_t reader : readers_by_input[pending[head]]) {
      if (!is_reader[reader]) {
        is_reader[reader] = true;
        pending.push_back(reader);
      }
    }
  }

  std::vector<CellNodeId> result;
  for (std::size_t i = 0; i < count; ++i) {
    if (is_reader[i]) {
      result.push_back(cells[i]);
    }
  }
  return result;
}

Value stamp_picture_origins(Value v, Arena& arena) {
  if (v.is_picture()) {
    return v.with_picture_origin(kFormulaResultPictureOrigin);
  }
  if (!v.is_array()) {
    return v;
  }
  const ArrayValue& array = *v.as_array();
  const std::size_t n = static_cast<std::size_t>(array.rows) * array.cols;
  if (std::none_of(array.cells, array.cells + n, [](const Value& cell) { return cell.is_picture(); })) {
    return v;
  }
  return map_array_with(
      array, [](const Value& cell) { return cell.with_picture_origin(kFormulaResultPictureOrigin); }, arena);
}

void commit_cell_result(Sheet& sheet, std::uint32_t row, std::uint32_t col, const CellResult& result) {
  sheet.set_cell_cached_value(row, col, result.value);
  if (result.detail.has_value()) {
    sheet.set_error_detail(row, col, *result.detail);
  } else if (result.clear) {
    sheet.clear_error_detail(row, col);
  }
}

bool stage_formula_cell(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Cell& staged,
                        const parser::AstNode** tree) {
  Sheet::CellRead read;
  sheet.read_formula_cell(row, col, read);
  if (!read.is_formula()) {
    return false;
  }
  *tree = read.tree_root();
  staged.formula_text.assign(read.formula_text());
  staged.array_block_rows = read.array_block_rows();
  staged.array_block_cols = static_cast<std::uint16_t>(read.array_block_cols());
  staged.dynamic_array = read.dynamic_array();
  return true;
}

CellResult evaluate_cell_for_recalc(Workbook& workbook, Sheet& sheet, const Cell& cell_data, std::uint32_t row,
                                    std::uint32_t col, const FunctionRegistry& registry, Arena& arena,
                                    const EvaluateCellOptions& opts) {
  const ErrorOriginScope origin_scope;
  HostEvalScope host_scope(sheet, row, col);
  EvalState local_state;
  EvalState* state = opts.read_observer;
  if (state == nullptr && opts.cycle_hits != nullptr) {
    state = &local_state;
  }
  if (state != nullptr) {
    state->observe_hits(opts.cycle_hits, &workbook);
  }
  const auto capture_touches = [&host_scope, state](CellResult result) {
    result.host_touches = host_scope.take_touches();
    if (state != nullptr) {
      result.cycle_hit = state->cycle_hit();
    }
    return result;
  };
  // Strip the leading '=' before parsing (the parser expects an expression,
  // not an assignment). `formula_text` is guaranteed non-empty by the
  // caller because we only feed formula cells through here. The shared
  // helper keeps this strip in lockstep across every recalc entry.
  const std::string_view src = strip_formula_prefix(cell_data.formula_text);

  const parser::AstNode* root = opts.tree != nullptr ? opts.tree : parse_formula_entry(src, arena);
  if (root == nullptr) {
    // Hard parse failure, or a valid prefix followed by unparseable trailing
    // tokens. Either way we refuse to evaluate a recovered prefix as if it
    // were the whole formula. #NAME? matches the existing recursive resolver
    // behaviour in `EvalContext::resolve_ref`. It is committed like any other
    // result, so a legacy array block keeps its rectangle.
    return capture_touches(
        classify_cell_result(workbook, registry, sheet, row, col, nullptr,
                             SpillCommitter(&sheet, row, col, opts.spill_release_callback, opts.spill_release_user_data)
                                 .commit(Value::error(ErrorCode::Name))));
  }

  // Build an EvalContext that authorises spill writes on `sheet` and
  // anchors the formula at the cell being evaluated. The context is
  // workbook-bound and state-less, so a formula-cell read short-circuits to
  // that cell's cached value instead of recursing into its formula text.
  // Both recalc paths need that: iterative calculation reads each SCC
  // member's last committed value, and the dependency-ordered path has
  // already computed every predecessor, so recursing would re-enter the
  // tree walker once per hop and exhaust its recursion budget on a long
  // chain. Ad-hoc evaluation, which does want recursive resolution, builds
  // its own `EvalContext` rather than coming through this recalc helper.
  EvalContext ctx = EvalContext::workbook_only(workbook, sheet)
                        .with_date1904(workbook.date1904())
                        .with_pinned_now(workbook.pinned_now())
                        .with_mutable_sheet(sheet)
                        .with_spill_release_callback(opts.spill_release_callback, opts.spill_release_user_data)
                        .with_dynamic_read_callback(opts.dynamic_read_callback, opts.dynamic_read_user_data)
                        .with_formula_cell(row, col)
                        .with_stored_formula_cell();
  // The recalc engine owns iterative-calc resolution (SCC detection + the
  // iterative solver). Each per-cell evaluation it issues must be a single
  // pass; suppress the `evaluate()`-level fixed-point driver so the two
  // mechanisms do not double-iterate or fight over divergence accounting.
  ctx = ctx.with_iterative_driver_suppressed();
  if (state != nullptr) {
    ctx = ctx.with_state(*state);
  }
  if (!cell_data.dynamic_array && cell_data.array_block_rows == 0U) {
    ctx = ctx.with_legacy_formula_cell();
  }

  // A legacy array formula fills its own block at a fixed size, never
  // spilling past it.
  if (cell_data.array_block_rows != 0U) {
    const Value whole = evaluate_array_formula(*root, arena, registry, ctx);
    const Value block = fit_array_block(whole, cell_data.array_block_rows, cell_data.array_block_cols, arena);
    return capture_touches(classify_cell_result(workbook, registry, sheet, row, col, root,
                                                ctx.dispatch_array_result(stamp_picture_origins(block, arena))));
  }
  Value result = evaluate(*root, arena, registry, ctx);
  // If the top-level evaluator produced an Array (e.g. a SEQUENCE() at the
  // anchor), commit the spill and return the anchor scalar. Mirrors the
  // logic in `EvalContext::resolve_ref` for recursive Array results.
  result = ctx.dispatch_array_result(stamp_picture_origins(result, arena));
  return capture_touches(classify_cell_result(workbook, registry, sheet, row, col, root, result));
}

void publish_host_touches(Workbook& workbook, CellNodeId cell, const std::vector<std::uint64_t>& touches) {
  const HostEvalScope* scope = HostEvalScope::current();
  if (scope != nullptr && scope->substitution()) {
    return;
  }
  workbook.host_tokens().commit_cell(cell, touches);
}

Value CyclicComponentEvaluator::evaluate(CellNodeId cell, EvalState* observer) {
  last_cell_.reset();
  last_touches_.clear();
  if (cell.sheet_id >= workbook_.sheet_count()) {
    return Value::error(ErrorCode::Ref);
  }
  Sheet& sheet = workbook_.sheet(cell.sheet_id);
  const parser::AstNode* tree = nullptr;
  if (!stage_formula_cell(sheet, cell.row, cell.col, staged_, &tree)) {
    // No formula text: nothing to evaluate. Blank keeps a value for the
    // solver to compare against.
    return Value::blank();
  }
  // Committed Text scalars survive the reset: `set_cell_cached_value`
  // deep-copies them into the cell, and `commit_spill` does the same for
  // Array results.
  arena_.reset();
  EvaluateCellOptions opts;
  opts.spill_release_callback = release_callback_;
  opts.spill_release_user_data = release_user_data_;
  opts.read_observer = observer;
  opts.tree = tree;
  if (log_ != nullptr) {
    log_->observe(cell, ordinal_, opts, nullptr);
    log_->note_iterative_member(cell, ordinal_);
  }
  CellResult result = evaluate_cell_for_recalc(workbook_, sheet, staged_, cell.row, cell.col, registry_, arena_, opts);
  arena_exhausted_ = arena_exhausted_ || arena_.exhausted();
  if (log_ != nullptr) {
    log_->end();
  }
  last_cell_ = cell;
  last_detail_ = result.detail;
  last_touches_ = std::move(result.host_touches);
  return result.value;
}

void CyclicComponentEvaluator::commit(CellNodeId cell, Value value, bool note_wave_commit) {
  if (cell.sheet_id >= workbook_.sheet_count()) {
    return;
  }
  Sheet& sheet = workbook_.sheet(cell.sheet_id);
  std::unique_lock<std::mutex> guard;
  if (commit_mutex_ != nullptr) {
    guard = std::unique_lock<std::mutex>(*commit_mutex_);
  }
  CellResult result;
  result.value = value;
  const bool publish_touches = last_cell_ == cell;
  if (publish_touches) {
    result.detail = last_detail_;
  }
  result.clear = !result.detail.has_value();
  commit_cell_result(sheet, cell.row, cell.col, result);
  if (guard.owns_lock()) {
    guard.unlock();
  }
  if (publish_touches && !arena_.exhausted()) {
    publish_host_touches(workbook_, cell, last_touches_);
  }
  if (note_wave_commit && log_ != nullptr) {
    log_->note_commit(cell, ordinal_);
  }
}

CyclicComponentEvaluator::SolveOutcome CyclicComponentEvaluator::solve(const std::vector<CellNodeId>& cells,
                                                                       const IterativeOptions& options,
                                                                       IterativeProgressCb progress,
                                                                       void* progress_user_data) {
  ComponentReadRecorder recorder(workbook_, cells);
  const IterativeOutcome iteration = run_iterative_solve(
      cells, options, [&](CellNodeId cell) { return recorder.evaluate(cell, *this); },
      [&](CellNodeId cell, Value value) { commit(cell, value); }, progress, progress_user_data);
  const auto members = read_cycle_members(recorder.trace().local_reads);
  SolveOutcome outcome;
  outcome.iteration = iteration;
  outcome.trace = recorder.take_trace();
  outcome.members.reserve(members.size());
  for (const std::size_t member : members) {
    if (member < cells.size()) {
      outcome.members.push_back(cells[member]);
    }
  }
  return outcome;
}

SettleOutcome settle_component_by_reads(const std::vector<CellNodeId>& cells, CyclicComponentEvaluator& evaluator) {
  ComponentReadRecorder recorder(evaluator.workbook(), cells);
  return settle_cycle_by_reads(
      cells.size(),
      [&](std::size_t i, std::vector<std::size_t>* reads, std::vector<ObservedReadRegion>* regions) {
        const Value value = recorder.evaluate(i, evaluator);
        *reads = recorder.trace().local_reads[i];
        *regions = recorder.trace().regions[i];
        return value;
      },
      [&](std::size_t i, Value value) { evaluator.commit(cells[i], value, false); });
}

}  // namespace eval
}  // namespace formulon
