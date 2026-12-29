//
// Implementation of `extract_deps`. See `dep_extractor.h` for the contract.

#include "eval/dep_extractor.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "eval/builtin_names.h"
#include "eval/cell_lazy.h"
#include "eval/declared_rect.h"
#include "eval/defined_name_resolve.h"
#include "eval/dep_graph.h"
#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/host_functions.h"
#include "eval/range_resolvers.h"
#include "eval/special_forms_catalog.h"
#include "eval/structured_ref.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "eval/volatile_tracker.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/reference.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/expected.h"
#include "utils/rect_iterator.h"
#include "utils/resource_budget.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// The rectangle a reference-valued expression can name, before evaluation
// picks which of its candidate references it returns. `sheet_explicit`
// records whether a qualifier fixed the sheet, since a bare `:` endpoint
// inherits the other endpoint's sheet.
struct Footprint {
  std::uint16_t sheet_id = 0;
  bool sheet_explicit = false;
  DeclaredRect rect;
};

// Walker state: collects results into `out`; past a few cells `seen` tracks
// the emitted ones so the dedup stays one O(N) pass. `name_stack` holds the
// definitions currently being expanded so a self-referential or mutually
// recursive defined name (`Loop = Loop + 1`) is broken silently rather than
// driving the walker into unbounded recursion. A defined-name body's tree is
// the one the workbook's name table keeps.
struct WalkState {
  struct EnvFrame;

  /// An expression as written, with the lexical environment and name scope it was written in: what a LET name or a
  /// LAMBDA parameter is bound to, resolved to the lambdas it can evaluate to only where the name is called.
  struct Producer {
    const parser::AstNode* node = nullptr;
    const EnvFrame* env = nullptr;
    std::uint16_t scope = 0;
  };

  struct LexicalBinding {
    // AST names are interned in the arena that owns the formula (or the name
    // table's kept body), so the binding can borrow the view for the duration
    // of this walk.
    std::string_view name;
    Producer producer;
    /// The reference a LET initialiser can name; empty for LAMBDA parameters
    /// and for initialisers that are not references.
    std::optional<Footprint> footprint;
    /// A reference written in the formula that this name binds, left unwalked:
    /// a value use of the name walks it, a position-only use (`ROW(r)`) does
    /// not, exactly as for the reference written in place.
    const parser::AstNode* deferred = nullptr;
    /// Whether the box what the name binds can name is known only at run time.
    bool dynamic = false;
  };

  /// One binding in a lexical environment, linked to the environment it extends. Frames live in `env_arena` for
  /// the whole walk, so an environment captured where a name is bound stays valid wherever the name is used.
  struct EnvFrame {
    LexicalBinding binding;
    const EnvFrame* parent;
  };

  ExtractedDeps* out;
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  std::uint16_t current_sheet_id;
  /// The formula cell's row, which a `[#This Row]` reference reads, and column: a name's relative body reads both.
  std::uint32_t current_row;
  std::uint32_t current_col;
  // Scope unqualified defined names resolve in: the formula's own sheet,
  // or the owning sheet while a sheet-local name's body is expanded.
  std::uint16_t name_scope_sheet_id;
  const Workbook* workbook;
  std::vector<const DefinedName*> name_stack;
  /// The innermost LET / LAMBDA binding in scope; nullptr at a formula's top and inside a defined name's body.
  const EnvFrame* env = nullptr;
  std::deque<EnvFrame> env_arena;
  std::vector<const parser::AstNode*> lambda_stack;
  /// The name bodies this formula cell shifts, each shifted once so that a node keeps identifying its lambda.
  std::vector<std::pair<const DefinedName*, const parser::AstNode*>> shifted_bodies{};
  Arena shifted_arena{};
  /// Lambda and defined-name bodies opened so far, by any of the walks.
  std::uint32_t body_opens = 0;
  /// The bodies walked into the current `out` since `body_opens` passed `kBodyOpenBudget`.
  std::vector<const void*> walked_once{};
  /// The same for the bodies scanned only for the facts kept here, whatever lambda value they are reached from.
  std::vector<const void*> scanned_once{};
  /// Set while such a scan runs.
  bool scanning = false;
  /// Set just before walking a call that sits in a position-only slot, and
  /// consumed by that call: the reference it returns is only positioned too.
  bool position_only_call = false;
  /// As `position_only_call`, for a call in a slot that reads only whether its cells hold formulas.
  bool formula_only_call = false;
  /// Set while walking a reference whose cells are read for their formulas only: the rectangles go
  /// to `ExtractedDeps::observed` instead of the dependencies.
  bool observing = false;
  /// Host-call facts, folded into `out` once the walk ends. Kept here so a
  /// lambda value's body, scanned into a scratch `out`, still contributes them.
  bool calls_external_name = false;
  bool host_thread_affine = false;
  bool host_recalc_always = false;
  bool calls_getpivotdata = false;
  /// Set when a footprint walk meets a LAMBDA already open in it: that branch is the recursion, whose results are the
  /// other branches', so a union skips it instead of giving up.
  bool footprint_reentered = false;
  /// Set when a footprint walk meets a box only the run time knows: a spill reference, whose rectangle follows the
  /// spill's current shape, or a called lambda whose result has no static footprint.
  bool footprint_dynamic = false;
};

const WalkState::LexicalBinding* lookup_lexical(std::string_view name, const WalkState& state) {
  for (const WalkState::EnvFrame* frame = state.env; frame != nullptr; frame = frame->parent) {
    if (parser::same_param_name(frame->binding.name, name)) {
      return &frame->binding;
    }
  }
  return nullptr;
}

// Bodies one formula's walk opens before it stops following each call: a chain of names or lambdas that each use
// the one before twice doubles the opens per link, while its evaluation can be short.
constexpr std::uint32_t kBodyOpenBudget = 4096U;

// Whether the walk is past its budget. The formula then recalculates every time, and each further body is walked
// once, for the facts its text alone gives.
bool body_budget_spent(WalkState& state) {
  if (state.body_opens < kBodyOpenBudget) {
    return false;
  }
  state.footprint_dynamic = true;
  return true;
}

// Whether the body of `owner` is to be walked: always within the budget, once past it.
bool take_body(const void* owner, WalkState& state) {
  if (!body_budget_spent(state)) {
    return true;
  }
  if (std::find(state.walked_once.begin(), state.walked_once.end(), owner) != state.walked_once.end()) {
    return false;
  }
  state.walked_once.push_back(owner);
  return true;
}

// Runs `run` with `flag` cleared, then restores it; `*raised` tells whether the run set it.
template <typename Run>
auto run_with_flag_cleared(bool& flag, bool* raised, Run run) -> decltype(run()) {
  const bool outer = flag;
  flag = false;
  auto out = run();
  *raised = flag;
  flag = outer;
  return out;
}

// Extends the current environment with `binding`; the caller restores `state.env` to leave the scope.
void push_binding(WalkState& state, const WalkState::LexicalBinding& binding) {
  state.env_arena.push_back(WalkState::EnvFrame{binding, state.env});
  state.env = &state.env_arena.back();
}

// The lexical binding an unqualified `NameRef` denotes, or nullptr for any
// other node.
const WalkState::LexicalBinding* lookup_unqualified_lexical(const parser::AstNode& node, const WalkState& state) {
  if (node.kind() == parser::NodeKind::NameRef && node.as_name_sheet().empty()) {
    return lookup_lexical(node.as_name(), state);
  }
  return nullptr;
}

// True for `Name`, `Sheet1!Name` and `[0]!Name`.
bool is_defined_name_ref(const parser::AstNode& node) {
  return node.kind() == parser::NodeKind::NameRef || parser::is_self_book_name_ref(node);
}

// Appends `item` unless `items` already holds it.
template <typename T>
void add_unique(std::vector<T>& items, T item) {
  if (std::find(items.begin(), items.end(), item) == items.end()) {
    items.push_back(std::move(item));
  }
}

// The key a lookup of `spelling` records: that of the definition it bound, so a spelling only a fold equates to
// the definition is still that definition's reader; the spelling's own when it bound nothing.
std::string bound_name_key(const DefinedName* bound, std::string_view spelling) {
  return name_record_key(bound != nullptr ? std::string_view(bound->name) : spelling);
}

// Records a lookup of table `table_name` under the key of the table it resolves to, else under its own spelling; an
// implicit (empty) table name records nothing.
void record_table_key(WalkState& state, std::string_view table_name) {
  if (table_name.empty()) {
    return;
  }
  const std::vector<TableMetadata>& tables = state.workbook->tables();
  const std::size_t index = sheet_names::resolve_table(tables, table_name);
  add_unique(state.out->tables,
             name_record_key(index != sheet_names::kNotFound ? std::string_view(tables[index].name) : table_name));
}

// Records a lookup in `scope` that falls back to the workbook scope.
void record_scoped_name_lookup(WalkState& state, std::int32_t scope, std::string key) {
  add_unique(state.out->names, NameRefKey{scope, key});
  add_unique(state.out->names, NameRefKey{NameRefKey::kBookScope, std::move(key)});
}

// Looks up a sheet by display name; false when no sheet matches.
bool find_sheet_index(const Workbook& workbook, std::string_view name, std::size_t* out) {
  const std::size_t idx = workbook.sheet_index_by_name(name);
  if (idx >= workbook.sheet_count()) {
    return false;
  }
  *out = idx;
  return true;
}

// The definition a `NameRef` denotes: `Sheet1!Name` in Sheet1's scope, an
// unqualified name in the formula's own. Records the lookup, hit or miss.
const DefinedName* find_name_ref_definition(const parser::AstNode& name_ref, WalkState& state) {
  if (name_ref.kind() == parser::NodeKind::ExternalRef) {
    // Only `[0]!Name` names a definition of this workbook.
    if (!parser::is_self_book_name_ref(name_ref)) {
      return nullptr;
    }
    const DefinedName* def = find_self_book_defined_name(*state.workbook, name_ref.as_external_ref_name());
    add_unique(state.out->names,
               NameRefKey{NameRefKey::kAnyScope, bound_name_key(def, name_ref.as_external_ref_name())});
    return def;
  }
  const std::string_view sheet = name_ref.as_name_sheet();
  if (!sheet.empty()) {
    std::size_t sheet_id = 0;
    if (!find_sheet_index(*state.workbook, sheet, &sheet_id)) {
      return nullptr;
    }
    const DefinedName* def =
        find_defined_name(*state.workbook, static_cast<std::uint16_t>(sheet_id), name_ref.as_name());
    record_scoped_name_lookup(state, static_cast<std::int32_t>(sheet_id), bound_name_key(def, name_ref.as_name()));
    return def;
  }
  const DefinedName* def = find_defined_name(*state.workbook, state.name_scope_sheet_id, name_ref.as_name());
  record_scoped_name_lookup(state, state.name_scope_sheet_id, bound_name_key(def, name_ref.as_name()));
  return def;
}

// The definition an unqualified call name denotes; records the lookup only on a hit, since a call name that
// resolves to nothing is a built-in or host call on every registration path.
const DefinedName* find_call_name_definition(std::string_view name, WalkState& state) {
  const DefinedName* def = find_defined_name(*state.workbook, state.name_scope_sheet_id, name);
  if (def != nullptr) {
    record_scoped_name_lookup(state, state.name_scope_sheet_id, bound_name_key(def, name));
  }
  return def;
}

// What a call's name binds to: a lexical binding first, else a visible defined name; neither for a built-in spelling.
struct CallNameTarget {
  const WalkState::LexicalBinding* lexical = nullptr;
  const DefinedName* defined = nullptr;
};

CallNameTarget call_name_target(std::string_view name, WalkState& state) {
  CallNameTarget target;
  if (call_binds_name(name)) {
    target.lexical = lookup_lexical(name, state);
    if (target.lexical == nullptr) {
      target.defined = find_call_name_definition(name, state);
    }
  }
  return target;
}

bool lambda_is_active(const parser::AstNode* lambda, const WalkState& state) noexcept {
  return std::find(state.lambda_stack.begin(), state.lambda_stack.end(), lambda) != state.lambda_stack.end();
}

// Resolves the sheet id for a `Reference`. Returns true and writes
// `*out_sheet_id` on success; returns false (and writes nothing) when the
// qualifier names an unknown sheet. An empty qualifier resolves to the
// current sheet.
bool resolve_sheet_id(const parser::Reference& ref, const WalkState& state, std::uint16_t* out_sheet_id) {
  if (ref.sheet.empty()) {
    *out_sheet_id = state.current_sheet_id;
    return true;
  }
  std::size_t idx = 0;
  if (!find_sheet_index(*state.workbook, ref.sheet, &idx)) {
    return false;
  }
  // `idx` is below `sheet_count()`, which `Workbook::kMaxSheets` bounds at
  // the 16-bit ceiling `CellNodeId::sheet_id` can address, so the narrowing
  // keeps the index intact.
  *out_sheet_id = static_cast<std::uint16_t>(idx);
  return true;
}

void add_range_dep(WalkState& state, CellRangeDependency range);

// Below this many cells a formula's dependencies dedupe by scanning them; most formulas name a few cells.
constexpr std::size_t kScannedCellDeps = 16U;

// Adds a single cell to the dependency set once, in first-seen order. `seen` stays empty while the set is
// scanned and holds every emitted cell once it takes over.
void add_cell_dep(WalkState& state, CellNodeId cell) {
  if (state.observing) {
    add_range_dep(state, CellRangeDependency{cell.sheet_id, cell.row, cell.row, cell.col, cell.col});
    return;
  }
  std::vector<CellNodeId>& deps = state.out->cell_deps;
  if (state.seen.empty()) {
    if (std::find(deps.begin(), deps.end(), cell) != deps.end()) {
      return;
    }
    if (deps.size() < kScannedCellDeps) {
      if (deps.empty()) {
        deps.reserve(4U);  // one allocation for the common one-to-four-cell formula
      }
      deps.push_back(cell);
      return;
    }
    state.seen.insert(deps.begin(), deps.end());
  }
  if (state.seen.insert(cell).second) {
    deps.push_back(cell);
  }
}

void add_range_dep(WalkState& state, CellRangeDependency range) {
  add_unique(state.observing ? state.out->observed : state.out->range_deps, range);
}

void add_three_d_span_dep(WalkState& state, std::size_t sheet_first, std::size_t sheet_last) {
  // A formula reader's per-sheet rectangles are observed; inserting a sheet into its span is no edit to them.
  if (state.observing || sheet_first >= kRangeNodeSheetId || sheet_last >= kRangeNodeSheetId) {
    return;
  }
  add_unique(state.out->three_d_spans, ThreeDSheetSpanDependency{static_cast<std::uint16_t>(sheet_first),
                                                                 static_cast<std::uint16_t>(sheet_last)});
}

// Registers `rect` on `sheet_id`. Every rectangle leaves here as either at
// most `kMaxMaterializedDependencyCells` per-cell edges or exactly one
// compact rectangle; no shape registers nothing.
void emit_rect(WalkState& state, std::uint16_t sheet_id, const DeclaredRect& rect) {
  const std::uint64_t area = static_cast<std::uint64_t>(rect.rows()) * rect.cols();
  if (rect.whole_axis || area > kMaxMaterializedDependencyCells) {
    add_range_dep(state, CellRangeDependency{sheet_id, rect.row_first, rect.row_last, rect.col_first, rect.col_last});
    return;
  }
  for (auto [r, c] : utils::RectRange(rect.row_first, rect.col_first, rect.row_last, rect.col_last)) {
    add_cell_dep(state, CellNodeId{sheet_id, r, c});
  }
}

// The footprint of a static endpoint pair. A bare side takes the other side's
// sheet; two qualified sides must agree, else the pair has no footprint.
std::optional<Footprint> pair_footprint(const parser::Reference& lhs, const parser::Reference& rhs,
                                        const WalkState& state) {
  const Expected<std::string_view, ErrorCode> merged = merge_sheet_qualifiers(lhs.sheet, rhs.sheet, state.workbook);
  if (!merged) {
    return std::nullopt;
  }
  parser::Reference probe{};
  probe.sheet = merged.value();
  Footprint out;
  if (!resolve_sheet_id(probe, state, &out.sheet_id)) {
    return std::nullopt;
  }
  const auto rect = declared_rect(lhs, rhs);
  if (!rect) {
    return std::nullopt;
  }
  out.sheet_explicit = !probe.sheet.empty();
  out.rect = rect.value();
  return out;
}

// Flattens the rectangle [lhs, rhs] into per-cell dependencies. Both
// endpoints must be plain `Ref` nodes; complex ranges (OFFSET-based,
// INDIRECT, etc.) are silently ignored — dynamic shapes cannot be statically
// resolved here. Whole-column / whole-row endpoints are captured as compact
// rectangles without flattening their 1,048,576 potential cells.
void emit_range_cells(WalkState& state, const parser::Reference& lhs, const parser::Reference& rhs) {
  // A malformed or mixed-axis pair is an evaluator error and is omitted.
  const std::optional<Footprint> footprint = pair_footprint(lhs, rhs, state);
  if (footprint) {
    emit_rect(state, footprint->sheet_id, footprint->rect);
  }
  if (rhs.sheet.empty() || rhs.sheet == lhs.sheet) {
    return;
  }
  // An operand or a whole formula reads the pair on the left end's sheet, whatever sheet the right end names.
  parser::Reference bare_rhs = rhs;
  bare_rhs.sheet = {};
  if (const std::optional<Footprint> left = pair_footprint(lhs, bare_rhs, state);
      left && (!footprint || left->sheet_id != footprint->sheet_id)) {
    emit_rect(state, left->sheet_id, left->rect);
  }
}

// Forward decl for the recursive walker.
void walk(const parser::AstNode& node, WalkState& state);

// What a lambda invocation binds to one parameter: the reference argument it leaves unwalked, if any, and the
// rectangle the argument can name, computed in the caller's scope.
struct BoundArg {
  const parser::AstNode* deferred = nullptr;
  std::optional<Footprint> footprint;
  /// The argument as written, which a call of the parameter resolves to the lambdas it can evaluate to.
  WalkState::Producer producer;
  /// Whether the box the argument can name is known only at run time.
  bool dynamic = false;
};

// The lexical binding a lambda parameter named `name` takes from `bound` (nullptr: no argument passed).
WalkState::LexicalBinding param_binding(std::string_view name, const BoundArg* bound) {
  if (bound == nullptr) {
    return WalkState::LexicalBinding{name, {}, std::nullopt, nullptr};
  }
  return WalkState::LexicalBinding{name, bound->producer, bound->footprint, bound->deferred, bound->dynamic};
}

// Per-parameter arguments of a lambda invocation.
using DeferredArgs = std::vector<BoundArg>;

// Opens `lambda` with each parameter bound to its argument in `args` (nullptr: none passed); returns the
// environment `close_lambda` restores.
const WalkState::EnvFrame* open_lambda(const parser::AstNode& lambda, const DeferredArgs* args, WalkState& state) {
  ++state.body_opens;
  state.lambda_stack.push_back(&lambda);
  const WalkState::EnvFrame* const outer = state.env;
  for (std::uint32_t i = 0; i < lambda.as_lambda_param_count(); ++i) {
    push_binding(state,
                 param_binding(lambda.as_lambda_param(i), args != nullptr && i < args->size() ? &(*args)[i] : nullptr));
  }
  return outer;
}

void close_lambda(const WalkState::EnvFrame* outer, WalkState& state) {
  state.env = outer;
  state.lambda_stack.pop_back();
}

// Walks, as value reads, the deferred arguments from index `first` on.
void walk_deferred_args(const DeferredArgs* args, std::size_t first, WalkState& state) {
  if (args == nullptr) {
    return;
  }
  for (std::size_t i = first; i < args->size(); ++i) {
    if ((*args)[i].deferred != nullptr) {
      walk(*(*args)[i].deferred, state);
    }
  }
}

// Walks a LAMBDA body as an *invoked* body. Parameter names extend the
// lexical environment for the duration so a parameter that collides
// with a workbook-scoped defined name short-circuits the `NameRef`
// expander instead of dragging that name's dependencies in.
//
// Only call this where the body is genuinely evaluated. A bare lambda
// *value* is not (see the `Lambda` case in `walk()`), and walking it
// would invent dependencies the formula never reads.
//
// `args` holds, per parameter, the deferred reference argument it binds
// (nullptr for an argument the caller walked itself) and the argument's
// footprint, which a `:` over the parameter reads. A deferred argument no
// parameter takes -- the body is already being walked, or the call passes too
// many -- is walked here as a value read.
void invoke_argument_lambdas(const DeferredArgs* args, WalkState& state);

void walk_invoked_lambda_body(const parser::AstNode& lambda, WalkState& state, const DeferredArgs* args) {
  if (lambda_is_active(&lambda, state)) {
    // The open walk took each parameter's box from the first call; a reference passed here can give another.
    if (args != nullptr && std::any_of(args->begin(), args->end(),
                                       [](const BoundArg& arg) { return arg.footprint.has_value() || arg.dynamic; })) {
      state.out->has_dynamic_reference = true;
    }
    // The recursion's own arguments can be lambdas the open walk never binds.
    invoke_argument_lambdas(args, state);
    walk_deferred_args(args, 0U, state);
    return;
  }
  if (!take_body(&lambda, state)) {
    invoke_argument_lambdas(args, state);
    walk_deferred_args(args, 0U, state);
    return;
  }
  const WalkState::EnvFrame* const outer = open_lambda(lambda, args, state);
  walk(lambda.as_lambda_body(), state);
  close_lambda(outer, state);
  walk_deferred_args(args, lambda.as_lambda_param_count(), state);
}

// Walks a lambda value's body as an invoked one into a scratch result, so
// only the facts kept on `state` itself survive.
void scan_lambda_value(const parser::AstNode& lambda, WalkState& state) {
  if (state.scanning) {
    walk_invoked_lambda_body(lambda, state, nullptr);
    return;
  }
  state.scanning = true;
  ExtractedDeps scratch;
  std::unordered_set<CellNodeId, CellNodeIdHash> scratch_seen;
  ExtractedDeps* const out = state.out;
  state.out = &scratch;
  state.seen.swap(scratch_seen);
  state.walked_once.swap(state.scanned_once);
  walk_invoked_lambda_body(lambda, state, nullptr);
  state.walked_once.swap(state.scanned_once);
  state.seen.swap(scratch_seen);
  state.out = out;
  state.scanning = false;
}

/// State `enter_defined_name_body` replaces and `leave_defined_name_body`
/// restores.
struct DefinedNameFrame {
  const WalkState::EnvFrame* saved_env = nullptr;
  std::uint16_t saved_scope = 0;
};

bool name_is_active(const DefinedName& def, const WalkState& state) {
  return std::find(state.name_stack.begin(), state.name_stack.end(), &def) != state.name_stack.end();
}

// The body `body` of `def` as the formula cell reads it.
const parser::AstNode* shifted_name_body(const DefinedName& def, const parser::AstNode& body, WalkState& state) {
  for (const auto& [shifted, root] : state.shifted_bodies) {
    if (shifted == &def) {
      return root;
    }
  }
  const parser::AstNode* root = name_body_at(body, state.current_row, state.current_col, state.shifted_arena);
  if (root != &body) {
    state.shifted_bodies.emplace_back(&def, root);
  }
  return root;
}

/// Returns `def`'s parsed body, kept by the workbook's name table and shifted to the formula cell, with the
/// name stack, scope and an empty lexical environment set for the walk. A
/// cyclic (`Loop = Loop + 1`, `A = B; B = A`), empty or unparseable body
/// yields nullptr with the state untouched: a silent skip, no volatility flag
/// and no diagnostic, like unknown sheets and out-of-bounds coordinates. A
/// non-null result must be paired with `leave_defined_name_body`.
const parser::AstNode* enter_defined_name_body(const DefinedName& def, WalkState& state, DefinedNameFrame& frame) {
  // Cycle detection by definition identity: a mixed-case re-entry
  // (`Foo` -> `=foo+1`) resolves to the same entry, while `Sheet1!X` naming
  // `Sheet2!X` reaches a different one.
  if (name_is_active(def, state)) {
    return nullptr;
  }

  const parser::AstNode* root = state.workbook->defined_name_table().parsed_body(def, &parse_name_body);
  if (root != nullptr) {
    root = shifted_name_body(def, *root, state);
  }
  if (root == nullptr) {
    return nullptr;  // Empty or unparseable (or valid-prefix-plus-garbage) formula: skip.
  }

  // Defined-name evaluation clears the caller's lexical NameEnv. Keep the
  // extractor's lexical environment isolated for the same reason: a LET
  // binding at the call site must not hide a workbook name referenced by the
  // definition body.
  ++state.body_opens;
  frame.saved_env = state.env;
  state.env = nullptr;
  // A sheet-local body binds its names in the owning sheet's scope, as
  // `resolve_defined_name` evaluates it.
  frame.saved_scope = state.name_scope_sheet_id;
  if (def.local_sheet_id >= 0 && static_cast<std::size_t>(def.local_sheet_id) < state.workbook->sheet_count()) {
    state.name_scope_sheet_id = static_cast<std::uint16_t>(def.local_sheet_id);
  }
  state.name_stack.push_back(&def);
  return root;
}

void leave_defined_name_body(WalkState& state, DefinedNameFrame& frame) {
  state.name_stack.pop_back();
  state.name_scope_sheet_id = frame.saved_scope;
  state.env = frame.saved_env;
}

/// Calls `fn` with `def`'s body between `enter_defined_name_body` and
/// `leave_defined_name_body`, which must stay paired; not at all when there is
/// no body to enter.
template <typename Fn>
void with_defined_name_body(const DefinedName& def, WalkState& state, const Fn& fn) {
  DefinedNameFrame frame;
  if (const parser::AstNode* body = enter_defined_name_body(def, state, frame)) {
    fn(*body);
    leave_defined_name_body(state, frame);
  }
}

// Walks a defined name's body as a value read, recursing into it through the shared `walk()`.
void expand_defined_name(const DefinedName& def, WalkState& state) {
  if (!take_body(&def, state)) {
    return;
  }
  with_defined_name_body(def, state, [&state](const parser::AstNode& body) { walk(body, state); });
}

BoundArg bind_arg(const parser::AstNode& expr, WalkState& state);
WalkState::LexicalBinding let_binding(const parser::AstNode& let, std::uint32_t index, WalkState& state);

// Pushes LET `node`'s bindings in order; returns the environment to restore when leaving its body.
const WalkState::EnvFrame* open_let(const parser::AstNode& node, WalkState& state) {
  const WalkState::EnvFrame* const outer = state.env;
  for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
    push_binding(state, let_binding(node, i, state));
  }
  return outer;
}

// What is done with each lambda a callee resolves to: `visit` runs with the state in the lambda's environment and
// name scope, given the arguments of the call that invokes it (nullptr: not known); `refused` runs instead for a
// call the walk cannot enter again because its lambda or name is already open.
struct LambdaVisitor {
  void (*visit)(const parser::AstNode& lambda, const DeferredArgs* args, WalkState& state, void* context);
  void (*refused)(const DeferredArgs* args, WalkState& state, void* context);
  /// Runs for a function that is called by a name it was given (`LET(f,SUMIF,f(...))`).
  void (*built_in)(std::string_view name, const DeferredArgs* args, WalkState& state, void* context);
  void* context;
};

// One run of `for_each_lambda`. `calls` holds the argument lists of the calls applied to the value, the next to
// bind last, so a curried lambda binds each call's arguments in turn. Each (node, environment, calls) is resolved
// once per run, which keeps a run linear in what it reaches however often bindings share a producer. The run owns
// every argument list it binds, one per (call node, environment, name scope): two applications share a list only
// when they bind the same arguments, so a list's address identifies what it binds for the whole run.
struct LambdaResolution {
  struct Key {
    const parser::AstNode* node;
    const WalkState::EnvFrame* env;
    std::vector<const DeferredArgs*> calls;
  };
  struct ArgList {
    const parser::AstNode* call;
    const WalkState::EnvFrame* env;
    std::uint16_t scope;
    DeferredArgs args;
  };
  WalkState& state;
  LambdaVisitor visitor;
  std::vector<const DeferredArgs*> calls;
  std::vector<Key> resolved;
  std::deque<ArgList> arg_lists;
  /// Whether a lambda bound the first call's arguments.
  bool site_bound = false;
  /// Whether a function can take them instead, which reads them as values.
  bool site_read = false;
  /// The names and curried lambdas this run opened past the walk's budget, each once.
  std::vector<const void*> opened_once;

  bool take_body(const void* owner) {
    if (!body_budget_spent(state)) {
      return true;
    }
    if (std::find(opened_once.begin(), opened_once.end(), owner) != opened_once.end()) {
      return false;
    }
    opened_once.push_back(owner);
    return true;
  }
};

void resolve_lambdas(const parser::AstNode& node, LambdaResolution& run);

void resolve_producer(const WalkState::Producer& producer, LambdaResolution& run) {
  if (producer.node == nullptr) {
    return;
  }
  WalkState& state = run.state;
  const WalkState::EnvFrame* const env = state.env;
  const std::uint16_t scope = state.name_scope_sheet_id;
  state.env = producer.env;
  state.name_scope_sheet_id = producer.scope;
  resolve_lambdas(*producer.node, run);
  state.env = env;
  state.name_scope_sheet_id = scope;
}

void resolve_named_lambdas(const DefinedName& def, LambdaResolution& run) {
  if (name_is_active(def, run.state)) {
    run.visitor.refused(run.calls.back(), run.state, run.visitor.context);
    return;
  }
  if (!run.take_body(&def)) {
    return;
  }
  with_defined_name_body(def, run.state, [&run](const parser::AstNode& body) { resolve_lambdas(body, run); });
}

// Binds the next call's arguments to `lambda`'s parameters and resolves the body for the calls after it; the last
// call invokes the lambda through the visitor.
void resolve_called_lambda(const parser::AstNode& lambda, LambdaResolution& run) {
  WalkState& state = run.state;
  const DeferredArgs* const args = run.calls.back();
  if (run.calls.size() == 1U) {
    run.site_bound = true;
    run.visitor.visit(lambda, args, state, run.visitor.context);
    return;
  }
  if (lambda_is_active(&lambda, state)) {
    run.visitor.refused(args, state, run.visitor.context);
    return;
  }
  if (!run.take_body(&lambda)) {
    return;
  }
  const WalkState::EnvFrame* const outer = open_lambda(lambda, args, state);
  run.calls.pop_back();
  resolve_lambdas(lambda.as_lambda_body(), run);
  run.calls.push_back(args);
  close_lambda(outer, state);
}

// What a call binds to each parameter, read in the caller's scope.
template <typename ArgAt>
DeferredArgs argument_footprints(std::uint32_t arity, ArgAt arg_at, WalkState& state) {
  DeferredArgs out;
  out.reserve(arity);
  for (std::uint32_t i = 0; i < arity; ++i) {
    out.push_back(bind_arg(arg_at(i), state));
  }
  return out;
}

// The arguments of `call`, whose `arg_at` gives each, bound in the current environment.
template <typename ArgAt>
const DeferredArgs& call_arg_list(const parser::AstNode& call, std::uint32_t arity, ArgAt arg_at,
                                  LambdaResolution& run) {
  WalkState& state = run.state;
  for (const LambdaResolution::ArgList& list : run.arg_lists) {
    if (list.call == &call && list.env == state.env && list.scope == state.name_scope_sheet_id) {
      return list.args;
    }
  }
  LambdaResolution::ArgList& list =
      run.arg_lists.emplace_back(LambdaResolution::ArgList{&call, state.env, state.name_scope_sheet_id, {}});
  list.args = argument_footprints(arity, arg_at, state);
  return list.args;
}

// Runs `resolve` with `call` applied, whose arguments `arg_at` gives.
template <typename ArgAt, typename Resolve>
void resolve_call_result(const parser::AstNode& call, std::uint32_t arity, ArgAt arg_at, LambdaResolution& run,
                         Resolve resolve) {
  run.calls.push_back(&call_arg_list(call, arity, arg_at, run));
  resolve();
  run.calls.pop_back();
}

// Finds the lambdas `node` can evaluate to: a LAMBDA, what a LET or LAMBDA name is bound to (in the environment
// it was bound in), a defined name's body, a LET body, what a call of any of these returns, and every argument
// of a built-in, which is how IF, CHOOSE, SWITCH and INDEX pass a lambda through. Every branch is followed.
void resolve_lambdas(const parser::AstNode& node, LambdaResolution& run) {
  WalkState& state = run.state;
  for (const LambdaResolution::Key& key : run.resolved) {
    if (key.node == &node && key.env == state.env && key.calls == run.calls) {
      return;
    }
  }
  run.resolved.push_back(LambdaResolution::Key{&node, state.env, run.calls});
  switch (node.kind()) {
    case parser::NodeKind::Lambda:
      resolve_called_lambda(node, run);
      return;
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef:
      if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(node, state); lexical != nullptr) {
        resolve_producer(lexical->producer, run);
      } else if (is_defined_name_ref(node)) {
        if (const DefinedName* def = find_name_ref_definition(node, state); def != nullptr) {
          resolve_named_lambdas(*def, run);
        } else if (node.kind() == parser::NodeKind::NameRef && node.as_name_sheet().empty() && run.calls.size() == 1U) {
          run.site_read = true;
          run.visitor.built_in(node.as_name(), run.calls.back(), state, run.visitor.context);
        }
      }
      return;
    case parser::NodeKind::LetBinding: {
      const WalkState::EnvFrame* const outer = open_let(node, state);
      resolve_lambdas(node.as_let_body(), run);
      state.env = outer;
      return;
    }
    case parser::NodeKind::LambdaCall: {
      if (parser::is_external_name_call(node)) {
        return;
      }
      const auto arg_at = [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_lambda_call_arg(i); };
      resolve_call_result(node, node.as_lambda_call_arity(), arg_at, run,
                          [&node, &run] { resolve_lambdas(node.as_lambda_call_callee(), run); });
      return;
    }
    case parser::NodeKind::Call: {
      const std::string_view name = node.as_call_name();
      const auto arg_at = [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_call_arg(i); };
      const CallNameTarget target = call_name_target(name, state);
      if (target.lexical != nullptr) {
        const WalkState::Producer producer = target.lexical->producer;
        resolve_call_result(node, node.as_call_arity(), arg_at, run,
                            [&producer, &run] { resolve_producer(producer, run); });
        return;
      }
      if (const DefinedName* def = target.defined; def != nullptr) {
        resolve_call_result(node, node.as_call_arity(), arg_at, run, [def, &run] { resolve_named_lambdas(*def, run); });
        return;
      }
      for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
        resolve_lambdas(node.as_call_arg(i), run);
      }
      return;
    }
    default:
      return;
  }
}

// Runs `visitor` on each lambda that calling `start` with `args` invokes; true when lambdas alone bind `args`.
template <typename Start>
bool for_each_lambda(const DeferredArgs* args, WalkState& state, LambdaVisitor visitor, Start start) {
  LambdaResolution run{state, visitor, {args}, {}, {}, false, false, {}};
  start(run);
  return run.site_bound && !run.site_read;
}

// SUMIF / AVERAGEIF, whose value range takes the criteria range's shape.
bool resizes_value_range(std::string_view call_name) {
  const std::string_view bare = strip_future_prefix(call_name);
  return strings::case_insensitive_eq(bare, "SUMIF") || strings::case_insensitive_eq(bare, "AVERAGEIF");
}

bool resizes_value_range(const parser::AstNode& call) {
  return call.as_call_arity() == 3U && resizes_value_range(call.as_call_name());
}

// The database functions: a formula criterion moves with the record, past the cells the arguments name.
bool is_database_function(std::string_view call_name) {
  constexpr std::string_view kNames[] = {"DSUM", "DCOUNT",   "DCOUNTA", "DAVERAGE", "DMAX", "DMIN",
                                         "DGET", "DPRODUCT", "DSTDEV",  "DSTDEVP",  "DVAR", "DVARP"};
  return std::any_of(std::begin(kNames), std::end(kNames),
                     [&](std::string_view name) { return strings::case_insensitive_eq(call_name, name); });
}

// The lambda helpers whose last argument is a callback fed element by element
// from source arguments, grouped by how their sources map to callback parameters.
enum class CallbackHelper { None, Map, ByRowOrCol, Fold };

CallbackHelper callback_helper_kind(std::string_view call_name) {
  const std::string_view bare = strip_future_prefix(call_name);
  if (strings::case_insensitive_eq(bare, "MAP")) {
    return CallbackHelper::Map;
  }
  if (strings::case_insensitive_eq(bare, "BYROW") || strings::case_insensitive_eq(bare, "BYCOL")) {
    return CallbackHelper::ByRowOrCol;
  }
  if (strings::case_insensitive_eq(bare, "REDUCE") || strings::case_insensitive_eq(bare, "SCAN")) {
    return CallbackHelper::Fold;
  }
  return CallbackHelper::None;
}

void invoke_lambda(const parser::AstNode& lambda, const DeferredArgs* args, WalkState& state, void* /*context*/) {
  walk_invoked_lambda_body(lambda, state, args);
}

// A recursive call: the open walk covers the body, not lambdas passed in afresh.
void invoke_refused_arguments(const DeferredArgs* args, WalkState& state, void* /*context*/) {
  invoke_argument_lambdas(args, state);
}

// A function that calls its lambda argument, or reads cells its arguments do not name, does so under any name.
void invoke_built_in(std::string_view name, const DeferredArgs* args, WalkState& state, void* /*context*/) {
  invoke_argument_lambdas(args, state);
  if (resizes_value_range(name) || is_database_function(name) || callback_helper_kind(name) != CallbackHelper::None) {
    state.out->has_dynamic_reference = true;
  }
}

constexpr LambdaVisitor kInvokeLambda{&invoke_lambda, &invoke_refused_arguments, &invoke_built_in, nullptr};

// Invokes, with arguments not known, the lambdas the arguments in `args` can evaluate to: what a call the walk
// cannot enter again does with lambdas passed to it.
void invoke_argument_lambdas(const DeferredArgs* args, WalkState& state) {
  if (args == nullptr) {
    return;
  }
  for (const BoundArg& arg : *args) {
    if (arg.producer.node != nullptr) {
      for_each_lambda(nullptr, state, kInvokeLambda,
                      [&arg](LambdaResolution& run) { resolve_producer(arg.producer, run); });
    }
  }
}

// Whether `node` is a LET body, a call of a call or a call of a LET or defined
// name, which can yield a lambda; a built-in's own result is walked by its call.
bool may_yield_lambda(const parser::AstNode& node, WalkState& state) {
  switch (node.kind()) {
    case parser::NodeKind::Lambda:
    case parser::NodeKind::LambdaCall:
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef:
      return true;
    case parser::NodeKind::LetBinding:
      return may_yield_lambda(node.as_let_body(), state);
    case parser::NodeKind::Call: {
      const CallNameTarget target = call_name_target(node.as_call_name(), state);
      return target.lexical != nullptr || target.defined != nullptr;
    }
    default:
      return false;
  }
}

// A builtin can use a lambda argument only by calling it (MAP, BYROW, REDUCE,
// GROUPBY, ...), so every lambda the argument can evaluate to is walked as an
// invoked body. Returns false for an argument that cannot yield one.
bool walk_callable_arg(const parser::AstNode& arg, WalkState& state, const DeferredArgs* args) {
  if (!may_yield_lambda(arg, state)) {
    return false;
  }
  if (arg.kind() != parser::NodeKind::Lambda) {
    walk(arg, state);
  }
  if (!for_each_lambda(args, state, kInvokeLambda, [&arg](LambdaResolution& run) { resolve_lambdas(arg, run); })) {
    walk_deferred_args(args, 0U, state);
  }
  return true;
}

// Resolves a `StructuredRef` node into a static rectangle on the table's
// owning sheet.
//
// Design (pin-the-rect, mirroring `walk_range_op`):
//   * The bracket payload is captured verbatim by the parser into the
//     node's `column` slot; we re-parse it through
//     `parse_structured_ref_payload` so multi-specifier (`#All`,
//     `#Headers`, ...) and column-range (`[ColA]:[ColB]`) forms flow
//     through a single resolver.
//   * `parse_structured_ref_payload` failures, missing tables, missing
//     columns, and `#Headers`/`#Totals` on tables that lack the
//     corresponding band all surface as `Expected` errors from
//     `resolve_structured_ref`. Every error path is a silent skip here:
//     the recalc engine cares only about *cells the formula reads*; if
//     the structured ref is unresolvable the evaluator will emit
//     `#NAME?` / `#REF!` at eval time and there are no static deps to
//     register.
//   * `[#This Row]` (`Table[@Col]`) pins the formula cell's own row; a
//     formula outside the table's data rows resolves to nothing here and
//     to `#VALUE!` in the evaluator.
//   * Table-resize events must trigger a dep re-extraction at the recalc
//     layer; this layer pins the rectangle once and never re-evaluates.
//
// Volatility is not affected: structured refs are not themselves
// volatile. A calculated column's own formula may reference a volatile
// function, but that volatility lives on the column's home cell and is
// the dep extractor's concern when *that* cell is registered, not here.
bool structured_ref_rect(const parser::AstNode& node, WalkState& state, std::uint16_t* out_sheet_id,
                         DeclaredRect* out_rect) {
  const std::string_view table_name = node.as_structured_ref_table();
  const std::string_view payload = node.as_structured_ref_column();

  auto sel_or = parse_structured_ref_payload(payload);
  if (!sel_or) {
    return false;  // Malformed payload: silent skip.
  }
  StructuredRefSelector sel = std::move(sel_or).value();
  sel.table_name = table_name;
  // Recorded before resolving: an edit that moves the table, adds a column or moves this reader into the
  // data rows can make a reference resolve that does not now.
  record_table_key(state, table_name);
  if ((sel.payload.specifiers & parser::StructuredRefSpecifiers::kThisRow) != 0U) {
    state.out->reads_this_row = true;
  }

  auto rect_or = resolve_structured_ref(sel, *state.workbook, state.current_row);
  if (!rect_or) {
    return false;  // Unknown table / column / missing band: silent skip.
  }
  const StructuredRefRange rect = std::move(rect_or).value();

  // `Workbook::kMaxSheets` keeps every real sheet index inside the 16-bit
  // `CellNodeId::sheet_id`. `rect` arrives from a resolved defined name, so
  // the bound is re-checked rather than assumed: a rectangle that cannot be
  // addressed contributes no edges instead of aliasing another sheet.
  if (rect.sheet_index >= kRangeNodeSheetId) {
    return false;
  }
  if (!Sheet::coord_in_grid(rect.row_first, rect.col_first) || !Sheet::coord_in_grid(rect.row_last, rect.col_last)) {
    return false;
  }
  *out_sheet_id = static_cast<std::uint16_t>(rect.sheet_index);
  *out_rect = DeclaredRect{rect.row_first, rect.row_last, rect.col_first, rect.col_last, /*whole_axis=*/false};
  return true;
}

void walk_structured_ref(const parser::AstNode& node, WalkState& state) {
  std::uint16_t sheet_id = 0;
  DeclaredRect rect;
  if (structured_ref_rect(node, state, &sheet_id, &rect)) {
    // A table column is unbounded from the extractor's point of view — the
    // table's own row count decides the area — so the rectangle passes the
    // same graph-footprint ceiling every other range shape does.
    emit_rect(state, sheet_id, rect);
  }
}

// Sets `out`'s sheet from two operands; false when both are qualified and disagree.
bool join_footprint_sheets(const Footprint& a, const Footprint& b, Footprint& out) {
  if (a.sheet_explicit && b.sheet_explicit && a.sheet_id != b.sheet_id) {
    return false;
  }
  out.sheet_explicit = a.sheet_explicit || b.sheet_explicit;
  out.sheet_id = a.sheet_explicit ? a.sheet_id : b.sheet_id;
  return true;
}

// Unions two footprints the way `:` composes its endpoints: two qualified
// sheets must agree, and a bare side takes the other side's sheet.
std::optional<Footprint> union_footprints(const Footprint& a, const Footprint& b) {
  Footprint out;
  if (!join_footprint_sheets(a, b, out)) {
    return std::nullopt;
  }
  out.rect.row_first = std::min(a.rect.row_first, b.rect.row_first);
  out.rect.row_last = std::max(a.rect.row_last, b.rect.row_last);
  out.rect.col_first = std::min(a.rect.col_first, b.rect.col_first);
  out.rect.col_last = std::max(a.rect.col_last, b.rect.col_last);
  out.rect.whole_axis = a.rect.whole_axis || b.rect.whole_axis;
  return out;
}

// The rectangle common to two footprints, as ` ` intersects its operands; nothing when they do not overlap.
std::optional<Footprint> intersect_footprints(const Footprint& a, const Footprint& b) {
  Footprint out;
  if (!join_footprint_sheets(a, b, out)) {
    return std::nullopt;
  }
  out.rect.row_first = std::max(a.rect.row_first, b.rect.row_first);
  out.rect.row_last = std::min(a.rect.row_last, b.rect.row_last);
  out.rect.col_first = std::max(a.rect.col_first, b.rect.col_first);
  out.rect.col_last = std::min(a.rect.col_last, b.rect.col_last);
  if (out.rect.row_first > out.rect.row_last || out.rect.col_first > out.rect.col_last) {
    return std::nullopt;
  }
  // A whole column meets a whole row in a bounded rectangle; only operands spanning the same axis stay whole.
  out.rect.whole_axis = a.rect.whole_axis && b.rect.whole_axis &&
                        (out.rect.rows() == Sheet::kMaxRows || out.rect.cols() == Sheet::kMaxCols);
  return out;
}

// Folds the branch `part` into the running union `acc`. Branches on different sheets, or of which only some name
// their sheet, have no common box: false, and the box is left to the run time.
bool fold_footprint(std::optional<Footprint>& acc, const Footprint& part, WalkState& state) {
  if (acc && (acc->sheet_explicit != part.sheet_explicit || acc->sheet_id != part.sheet_id)) {
    acc.reset();
    state.footprint_dynamic = true;
    return false;
  }
  acc = acc ? union_footprints(*acc, part) : std::optional<Footprint>(part);
  return true;
}

std::optional<Footprint> reference_footprint(const parser::AstNode& node, WalkState& state);

// The footprint of a lambda's result with each parameter bound to the
// footprint in `params` (nullptr: none passed); nothing while the same lambda is already open.
std::optional<Footprint> lambda_result_footprint(const parser::AstNode& lambda, const DeferredArgs* params,
                                                 WalkState& state) {
  if (lambda_is_active(&lambda, state)) {
    state.footprint_reentered = true;
    return std::nullopt;
  }
  if (body_budget_spent(state)) {
    return std::nullopt;
  }
  const WalkState::EnvFrame* const outer = open_lambda(lambda, params, state);
  std::optional<Footprint> out = reference_footprint(lambda.as_lambda_body(), state);
  close_lambda(outer, state);
  return out;
}

// The union of the result footprints of the lambdas a call resolves to. A branch whose body is a literal or that
// re-enters an open lambda names no reference of its own; any other branch without a static footprint, a union
// across sheets, or a call that resolves to no lambda at all leaves the box to the run time.
struct FootprintFold {
  std::optional<Footprint> acc;
  bool visited = false;
  bool unknown = false;
  bool reentered = false;
  bool failed = false;
};

// A recursive call is the recursion, whose results are the other branches'.
void note_footprint_reentry(const DeferredArgs* /*args*/, WalkState& /*state*/, void* context) {
  static_cast<FootprintFold*>(context)->reentered = true;
}

// What a function returns under another name is known at run time.
void fold_built_in_footprint(std::string_view /*name*/, const DeferredArgs* /*args*/, WalkState& /*state*/,
                             void* context) {
  static_cast<FootprintFold*>(context)->unknown = true;
}

void fold_lambda_footprint(const parser::AstNode& lambda, const DeferredArgs* args, WalkState& state, void* context) {
  FootprintFold& fold = *static_cast<FootprintFold*>(context);
  fold.visited = true;
  bool reentered = false;
  const std::optional<Footprint> part = run_with_flag_cleared(
      state.footprint_reentered, &reentered, [&] { return lambda_result_footprint(lambda, args, state); });
  if (part) {
    fold.failed = fold.failed || !fold_footprint(fold.acc, *part, state);
    return;
  }
  const parser::NodeKind body = lambda.as_lambda_body().kind();
  if (reentered) {
    note_footprint_reentry(args, state, context);
  } else if (body != parser::NodeKind::Literal && body != parser::NodeKind::ErrorLiteral) {
    fold.unknown = true;
  }
}

// The footprint of what a call of the value `start` resolves to returns, given `params`.
template <typename Start>
std::optional<Footprint> called_footprint(const DeferredArgs& params, WalkState& state, Start start) {
  FootprintFold fold;
  for_each_lambda(&params, state,
                  LambdaVisitor{&fold_lambda_footprint, &note_footprint_reentry, &fold_built_in_footprint, &fold},
                  start);
  if (fold.failed || fold.unknown || (!fold.visited && !fold.reentered)) {
    state.footprint_dynamic = true;
  }
  if (fold.failed) {
    return std::nullopt;
  }
  if (!fold.acc && fold.reentered) {
    state.footprint_reentered = true;
  }
  return fold.acc;
}

// The footprint of a reference-returning call: the union over every argument
// that can be the returned reference. Literal arguments name no reference
// (the `:` fails if one is picked) and are skipped. A trim returns a part of
// its first argument; a call of a LET-bound or defined LAMBDA, its body's result.
std::optional<Footprint> call_footprint(const parser::AstNode& node, WalkState& state) {
  const std::string_view name = node.as_call_name();
  const std::uint32_t arity = node.as_call_arity();
  const CallNameTarget target = call_name_target(name, state);
  const auto arg_at = [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_call_arg(i); };
  if (target.lexical != nullptr) {
    const WalkState::Producer producer = target.lexical->producer;
    return called_footprint(argument_footprints(arity, arg_at, state), state,
                            [&producer](LambdaResolution& run) { resolve_producer(producer, run); });
  }
  if (const DefinedName* def = target.defined; def != nullptr) {
    return called_footprint(argument_footprints(arity, arg_at, state), state,
                            [def](LambdaResolution& run) { resolve_named_lambdas(*def, run); });
  }
  if (VolatileTracker::is_dynamic_reference_function(name) || !is_reference_call_name(name)) {
    return std::nullopt;
  }
  const LazyEntry* entry = find_lazy_entry(strip_future_prefix(name));
  const bool trimmed = entry != nullptr && entry->ref_result == RefResult::kTrimmed;
  std::optional<Footprint> acc;
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = node.as_call_arg(i);
    const bool carries = is_reference_carrying_arg(name, i, arity) || (trimmed && i == 0U);
    if (!carries || arg.kind() == parser::NodeKind::Literal || arg.kind() == parser::NodeKind::ErrorLiteral) {
      continue;
    }
    bool reentered = false;
    const std::optional<Footprint> part =
        run_with_flag_cleared(state.footprint_reentered, &reentered, [&] { return reference_footprint(arg, state); });
    if (!part && reentered) {
      continue;
    }
    // A branch without a static box names no reference, or one whose read is recorded when it is taken.
    if (part && !fold_footprint(acc, *part, state)) {
      return std::nullopt;
    }
  }
  return acc;
}

// The rectangle `node` can name when used as a reference, or nothing when
// that is not statically knowable (OFFSET / INDIRECT, a non-reference
// expression). A LET or LAMBDA name takes the footprint of what it binds.
std::optional<Footprint> reference_footprint(const parser::AstNode& node, WalkState& state) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
      return pair_footprint(node.as_ref(), node.as_ref(), state);

    case parser::NodeKind::RangeOp: {
      parser::Reference lhs{};
      parser::Reference rhs{};
      if (declared_rect_endpoint_pair(node, &lhs, &rhs, state.workbook)) {
        return pair_footprint(lhs, rhs, state);
      }
      std::optional<Footprint> acc = reference_footprint(node.as_range_operand(0), state);
      for (std::uint32_t i = 1; acc && i < node.as_range_arity(); ++i) {
        const std::optional<Footprint> part = reference_footprint(node.as_range_operand(i), state);
        acc = part ? union_footprints(*acc, *part) : std::nullopt;
      }
      return acc;
    }

    case parser::NodeKind::UnionOp: {
      std::optional<Footprint> acc;
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        const std::optional<Footprint> part = reference_footprint(node.as_union_child(i), state);
        if (!part) {
          return std::nullopt;
        }
        if (!fold_footprint(acc, *part, state)) {
          return std::nullopt;
        }
      }
      return acc;
    }

    case parser::NodeKind::StructuredRef: {
      Footprint out;
      if (!structured_ref_rect(node, state, &out.sheet_id, &out.rect)) {
        return std::nullopt;
      }
      out.sheet_explicit = true;
      return out;
    }

    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef: {
      if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(node, state); lexical != nullptr) {
        state.footprint_dynamic = state.footprint_dynamic || lexical->dynamic;
        return lexical->footprint;
      }
      const DefinedName* def = find_name_ref_definition(node, state);
      if (def == nullptr || body_budget_spent(state)) {
        return std::nullopt;
      }
      std::optional<Footprint> out;
      with_defined_name_body(*def, state, [&](const parser::AstNode& body) { out = reference_footprint(body, state); });
      return out;
    }

    case parser::NodeKind::Call:
      return call_footprint(node, state);

    case parser::NodeKind::SpillRef:
      state.footprint_dynamic = true;
      return std::nullopt;

    case parser::NodeKind::ImplicitIntersection:
      return reference_footprint(node.as_implicit_intersection_operand(), state);

    case parser::NodeKind::IntersectOp: {
      const std::optional<Footprint> lhs = reference_footprint(node.as_intersect_lhs(), state);
      const std::optional<Footprint> rhs = reference_footprint(node.as_intersect_rhs(), state);
      if (lhs && rhs) {
        return intersect_footprints(*lhs, *rhs);
      }
      return lhs ? lhs : rhs;
    }

    case parser::NodeKind::LetBinding: {
      const WalkState::EnvFrame* const outer = open_let(node, state);
      std::optional<Footprint> out = reference_footprint(node.as_let_body(), state);
      state.env = outer;
      return out;
    }

    case parser::NodeKind::LambdaCall: {
      const parser::AstNode& callee = node.as_lambda_call_callee();
      if (parser::is_external_name_call(node)) {
        return std::nullopt;
      }
      const auto arg_at = [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_lambda_call_arg(i); };
      return called_footprint(argument_footprints(node.as_lambda_call_arity(), arg_at, state), state,
                              [&callee](LambdaResolution& run) { resolve_lambdas(callee, run); });
    }

    default:
      return std::nullopt;
  }
}

// Whether CELL's info_type is a constant that reads the referenced cell's
// value, which makes the reference a static read.
bool cell_info_is_constant_value_read(const parser::AstNode& call) {
  if (call.as_call_arity() < 1U || call.as_call_arg(0).kind() != parser::NodeKind::Literal) {
    return false;
  }
  const Value& info = call.as_call_arg(0).as_literal();
  return info.is_text() && cell_info_reads_value(info.as_text());
}

// A CELL reference is only positioned unless a constant info_type reads its
// value; a computed info_type's read is reported at run time instead.
bool cell_info_is_positional(const parser::AstNode& call) {
  return !cell_info_is_constant_value_read(call);
}

// True when builtin `name` may read a cell no formula text names: OFFSET / INDIRECT, and CELL
// with a computed info_type. A null `call` is the function taken as a value, whose arguments
// are unknown.
bool reads_cells_at_run_time(std::string_view name, const parser::AstNode* call) {
  if (VolatileTracker::is_dynamic_reference_function(name)) {
    return true;
  }
  if (!strings::case_insensitive_eq(strip_future_prefix(name), "CELL")) {
    return false;
  }
  return call == nullptr || (call->as_call_arity() == 2U && call->as_call_arg(0).kind() != parser::NodeKind::Literal);
}

// What a builtin reads of a reference argument other than its values.
enum class ReferenceUse : std::uint8_t {
  kValues,
  // Only the position or shape: a static reference there is no dependency, so `=ROW(A1)` in A1 is not
  // circular. OFFSET's base only anchors the rectangle it returns, whose cells are recorded when it runs.
  kPosition,
  // Only whether the cells hold formulas, and which (ISFORMULA, FORMULATEXT): no dependency either, so
  // `=ISFORMULA(A1)` in A1 is not circular; the rectangle is observed, and a formula edit there wakes the reader.
  kFormula,
};

struct ReferenceOnlyArg {
  std::string_view name;
  std::uint32_t arg_index;
  ReferenceUse use;
  /// Further condition on the call, or nullptr when the slot always qualifies.
  bool (*applies)(const parser::AstNode& call);
};
constexpr ReferenceOnlyArg kReferenceOnlyArgs[] = {
    {"ROW", 0U, ReferenceUse::kPosition, nullptr},      {"COLUMN", 0U, ReferenceUse::kPosition, nullptr},
    {"ROWS", 0U, ReferenceUse::kPosition, nullptr},     {"COLUMNS", 0U, ReferenceUse::kPosition, nullptr},
    {"AREAS", 0U, ReferenceUse::kPosition, nullptr},    {"ISREF", 0U, ReferenceUse::kPosition, nullptr},
    {"SHEET", 0U, ReferenceUse::kPosition, nullptr},    {"SHEETS", 0U, ReferenceUse::kPosition, nullptr},
    {"OFFSET", 0U, ReferenceUse::kPosition, nullptr},   {"CELL", 1U, ReferenceUse::kPosition, &cell_info_is_positional},
    {"ISFORMULA", 0U, ReferenceUse::kFormula, nullptr}, {"FORMULATEXT", 0U, ReferenceUse::kFormula, nullptr},
};

ReferenceUse reference_arg_use(const parser::AstNode& call, std::uint32_t arg_index) {
  const std::string_view bare = strip_future_prefix(call.as_call_name());
  for (const ReferenceOnlyArg& e : kReferenceOnlyArgs) {
    if (e.arg_index == arg_index && strings::case_insensitive_eq(bare, e.name) &&
        (e.applies == nullptr || e.applies(call))) {
      return e.use;
    }
  }
  return ReferenceUse::kValues;
}

// True for a reference whose rectangle is fixed by the formula text: a `Ref`,
// a static `:` chain, a 3-D or structured reference, a union or intersection
// of those, or a defined name standing for one, or a LET / LAMBDA name bound
// to such a reference written in the formula. A spill or a computed endpoint
// is not.
bool is_static_reference(const parser::AstNode& node, WalkState& state) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::Ref3D:
      return true;
    // A positioned table reference reads no cell, but the table's position is its result.
    case parser::NodeKind::StructuredRef:
      record_table_key(state, node.as_structured_ref_table());
      return true;
    case parser::NodeKind::RangeOp: {
      parser::Reference lhs{};
      parser::Reference rhs{};
      return declared_rect_endpoint_pair(node, &lhs, &rhs, state.workbook);
    }
    case parser::NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        if (!is_static_reference(node.as_union_child(i), state)) {
          return false;
        }
      }
      return true;
    case parser::NodeKind::IntersectOp:
      return is_static_reference(node.as_intersect_lhs(), state) && is_static_reference(node.as_intersect_rhs(), state);
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef: {
      if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(node, state); lexical != nullptr) {
        return lexical->deferred != nullptr;
      }
      const DefinedName* def = find_name_ref_definition(node, state);
      if (def == nullptr || body_budget_spent(state)) {
        return false;
      }
      bool is_static = false;
      with_defined_name_body(*def, state,
                             [&](const parser::AstNode& body) { is_static = is_static_reference(body, state); });
      return is_static;
    }
    default:
      return false;
  }
}

// The reference written in the formula that binding `node` to a LET name or
// a LAMBDA parameter can leave unwalked: a static reference spelled without
// names, or a name already bound to one. nullptr for anything else, which is
// walked where it is bound.
const parser::AstNode* deferrable_reference(const parser::AstNode& node, WalkState& state) {
  switch (node.kind()) {
    case parser::NodeKind::Ref:
    case parser::NodeKind::Ref3D:
    case parser::NodeKind::StructuredRef:
    case parser::NodeKind::RangeOp:
      return is_static_reference(node, state) ? &node : nullptr;
    case parser::NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        if (deferrable_reference(node.as_union_child(i), state) != &node.as_union_child(i)) {
          return nullptr;
        }
      }
      return &node;
    case parser::NodeKind::NameRef:
      if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(node, state); lexical != nullptr) {
        return lexical->deferred;
      }
      return nullptr;
    default:
      return nullptr;
  }
}

// What binding `expr` to a name records: the reference left unwalked, the
// rectangle it can name, and the expression itself in the environment it is
// read in, which a call of the name resolves to the lambdas it can yield.
BoundArg bind_arg(const parser::AstNode& expr, WalkState& state) {
  bool dynamic = false;
  BoundArg out = run_with_flag_cleared(state.footprint_dynamic, &dynamic, [&] {
    return BoundArg{deferrable_reference(expr, state), reference_footprint(expr, state),
                    WalkState::Producer{&expr, state.env, state.name_scope_sheet_id}, false};
  });
  out.dynamic = dynamic;
  return out;
}

// The lexical binding LET binding `index` of `let` introduces, read in the scope the earlier bindings leave.
WalkState::LexicalBinding let_binding(const parser::AstNode& let, std::uint32_t index, WalkState& state) {
  const BoundArg bound = bind_arg(let.as_let_binding_expr(index), state);
  return param_binding(let.as_let_binding_name(index), &bound);
}

// The leading cells a spelled one-wide whole-axis value range (`B:B`) of
// SUMIF / AVERAGEIF reads against a static criteria range that is not
// whole-axis: as many as the criteria range holds, from the line's start.
std::optional<Footprint> leading_value_cells(const parser::AstNode& call, WalkState& state) {
  const parser::AstNode& criteria_arg = call.as_call_arg(0);
  const parser::AstNode& value_arg = call.as_call_arg(2);
  const parser::Reference* lhs = nullptr;
  const parser::Reference* rhs = nullptr;
  if (!declared_rect_endpoints(value_arg, &lhs, &rhs) || !is_static_reference(criteria_arg, state)) {
    return std::nullopt;
  }
  const std::optional<Footprint> criteria = reference_footprint(criteria_arg, state);
  std::optional<Footprint> values = reference_footprint(value_arg, state);
  if (!criteria || !values || criteria->rect.whole_axis) {
    return std::nullopt;
  }
  const std::size_t count = static_cast<std::size_t>(criteria->rect.rows()) * criteria->rect.cols();
  if (!leading_cells_of_whole_line(values->rect, count, &values->rect)) {
    return std::nullopt;
  }
  return values;
}

// `reference_footprint` of a node that also marks its reader as
// resolving the box at run time when the footprint walk meets a box only the run time knows.
std::optional<Footprint> dynamic_aware_footprint(const parser::AstNode& node, WalkState& state) {
  bool dynamic = false;
  std::optional<Footprint> out =
      run_with_flag_cleared(state.footprint_dynamic, &dynamic, [&] { return reference_footprint(node, state); });
  if (dynamic) {
    state.out->has_dynamic_reference = true;
  }
  return out;
}

// SUMIF / AVERAGEIF read their value range from its top-left cell in the
// criteria range's shape, whatever the value range's own size. Static
// references give that rectangle exactly; a computed one may sit anywhere in
// its footprint, so the rectangle grows from every possible top-left. A
// one-wide whole-axis value range is read for its leading cells when the
// criteria range is fixed, and otherwise walked whole. A whole-axis criteria
// range resizes to its populated length, which no static extent bounds short
// of the sheet: the formula reads that part dynamically instead, as it does
// when either range is a spill, whose shape is known at run time.
void emit_resized_value_range(const parser::AstNode& call, WalkState& state) {
  if (const std::optional<Footprint> lead = leading_value_cells(call, state)) {
    emit_rect(state, lead->sheet_id, lead->rect);
    return;
  }
  const parser::AstNode& criteria_arg = call.as_call_arg(0);
  const parser::AstNode& value_arg = call.as_call_arg(2);
  const std::optional<Footprint> criteria = dynamic_aware_footprint(criteria_arg, state);
  const std::optional<Footprint> values = dynamic_aware_footprint(value_arg, state);
  if (!criteria || !values || values->rect.whole_axis) {
    return;
  }
  if (criteria->rect.whole_axis) {
    state.out->has_dynamic_reference = true;
    return;
  }
  const bool exact = is_static_reference(value_arg, state);
  const std::uint32_t row_base = exact ? values->rect.row_first : values->rect.row_last;
  const std::uint32_t col_base = exact ? values->rect.col_first : values->rect.col_last;
  DeclaredRect rect;
  rect.row_first = values->rect.row_first;
  rect.col_first = values->rect.col_first;
  rect.row_last = std::min(row_base + criteria->rect.rows() - 1U, Sheet::kMaxRows - 1U);
  rect.col_last = std::min(col_base + criteria->rect.cols() - 1U, Sheet::kMaxCols - 1U);
  emit_rect(state, values->sheet_id, rect);
}

// The source argument whose cells callback parameter `param` of helper
// `kind` receives: MAP's arrays in order, BYROW / BYCOL's array, REDUCE /
// SCAN's array (their accumulator is a result, not a source). -1 for none.
int callback_source_arg(CallbackHelper kind, std::uint32_t arity, std::uint32_t param) {
  if (kind == CallbackHelper::Map) {
    return param + 1U < arity ? static_cast<int>(param) : -1;
  }
  if (kind == CallbackHelper::ByRowOrCol) {
    return (arity == 2U && param == 0U) ? 0 : -1;
  }
  return (arity == 3U && param == 1U) ? 1 : -1;
}

// Handles `NodeKind::RangeOp` specifically so the inner Ref endpoints are
// not double-counted as scalar reads.
//
// A spill endpoint, written or reached through a name, a LET / LAMBDA binding
// or a reference-returning call, bounds a box that follows the spill's current
// shape: the reader resolves it at run time without being volatile.
void walk_range_op(const parser::AstNode& node, WalkState& state) {
  const parser::AstNode& lhs = node.as_range_operand(0);
  const parser::AstNode& rhs = node.as_range_operand(1);

  if (node.as_range_arity() == 2U && lhs.kind() == parser::NodeKind::Ref && rhs.kind() == parser::NodeKind::Ref) {
    emit_range_cells(state, lhs.as_ref(), rhs.as_ref());
    return;
  }

  // Otherwise descend into every endpoint so any nested `Ref` / `Call` is still
  // visited, then register the bounding box the `:` reads. An endpoint that
  // is a reference-returning call contributes every reference it could
  // return (`A1:INDEX(C1:C10,n)` reads within A1:C10); OFFSET / INDIRECT
  // endpoints have no static footprint and rely on their volatility.
  for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
    walk(node.as_range_operand(i), state);
  }
  if (const std::optional<Footprint> footprint = dynamic_aware_footprint(node, state)) {
    emit_rect(state, footprint->sheet_id, footprint->rect);
  }
}

void walk_ref(const parser::AstNode& node, WalkState& state) {
  const parser::Reference& ref = node.as_ref();
  emit_range_cells(state, ref, ref);
}

void walk_spill_ref(const parser::AstNode& node, WalkState& state) {
  // `A1#` semantically reads the spill region anchored at A1. The set
  // of cells in the region is dynamic (depends on the spill's current
  // shape), so we conservatively register only the anchor as a direct
  // dep: any change at the anchor invalidates the whole region by
  // construction in `Sheet::clear_spill`.
  if (const parser::AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
    // A computed anchor names no cell until the formula runs, so there
    // is nothing static to register for the region itself. Walking the
    // sub-expression still records the references it reads and any
    // volatile call it makes, which is what keeps
    // `=SUM(OFFSET(A1,1,0)#)` recalculating.
    walk(*anchor, state);
    return;
  }
  const parser::Reference& ref = node.as_spill_ref();
  if (!Sheet::coord_in_grid(ref.row, ref.col)) {
    return;
  }
  std::uint16_t sheet_id = 0;
  if (!resolve_sheet_id(ref, state, &sheet_id)) {
    return;
  }
  add_cell_dep(state, CellNodeId{sheet_id, ref.row, ref.col});
}

void walk_ref3d(const parser::AstNode& node, WalkState& state) {
  // A 3-D reference reads the same cell (or cell rectangle) on every
  // sheet in the inclusive workbook-order span. Register a cell dep per
  // (sheet, area cell) so an edit to any of them invalidates this
  // formula.
  const parser::Reference& cell = node.as_ref3d_cell();
  const bool is_range = node.as_ref3d_is_range();
  const parser::Reference& cell_end = node.as_ref3d_cell_end();
  const auto normalized = declared_rect(cell, is_range ? cell_end : cell);
  if (!normalized) {
    return;
  }
  std::size_t begin_idx = 0;
  std::size_t end_idx = 0;
  if (!find_sheet_index(*state.workbook, node.as_ref3d_sheet_begin(), &begin_idx) ||
      !find_sheet_index(*state.workbook, node.as_ref3d_sheet_end(), &end_idx)) {
    return;  // Missing endpoint: evaluator surfaces #REF! at eval time.
  }
  const std::size_t lo = std::min(begin_idx, end_idx);
  const std::size_t hi = std::max(begin_idx, end_idx);
  add_three_d_span_dep(state, lo, hi);
  // The shared rectangle is read once per sheet in the span, so the
  // graph-footprint ceiling is applied to it before the span multiplies
  // the cost.
  for (std::size_t s = lo; s <= hi; ++s) {
    emit_rect(state, static_cast<std::uint16_t>(s), normalized.value());
  }
}

// A call name the evaluator resolves to nothing of its own: no lazy entry,
// special form or built-in of any profile. Only a host function can answer it.
bool names_external_function(std::string_view call_name) {
  const std::string_view name = strip_storage_prefix(call_name);
  std::uint32_t min_arity = 0;
  std::uint32_t max_arity = 0;
  return default_registry().lookup(name) == nullptr && find_lazy_entry(name) == nullptr &&
         !find_special_form_arity(name, &min_arity, &max_arity);
}

// Records a call that the host can answer.
void note_external_call(std::string_view written, WalkState& state) {
  state.calls_external_name = true;
  if (const HostFunctionEntry* host = state.workbook->find_called_host_function(written); host != nullptr) {
    state.host_recalc_always = state.host_recalc_always || host->spec.recalc_always;
    state.host_thread_affine = state.host_thread_affine || !host->spec.thread_safe;
  }
}

// Records what builtin or host function `name` makes the formula: volatile, a run-time cell
// reader, a host call. `call` is the call node, or null for the function taken as a value.
void note_builtin_flags(std::string_view name, const parser::AstNode* call, WalkState& state) {
  if (strings::case_insensitive_eq(strip_storage_prefix(name), "GETPIVOTDATA")) {
    state.calls_getpivotdata = true;
  }
  if (VolatileTracker::is_volatile_function(name)) {
    state.out->is_volatile = true;
    if (reads_cells_at_run_time(name, call)) {
      state.out->has_dynamic_reference = true;
    }
  }
  if (names_external_function(name)) {
    note_external_call(name, state);
  }
}

void walk_name_ref(const parser::AstNode& node, WalkState& state) {
  // Lexical LET / LAMBDA bindings shadow workbook names. A binding's
  // initializer or argument was walked where it was bound, unless it is a
  // deferred reference, which this value read walks now.
  if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(node, state); lexical != nullptr) {
    if (lexical->deferred != nullptr) {
      walk(*lexical->deferred, state);
    }
    return;
  }
  // Resolve against the workbook's defined-name list. A miss (the name
  // is undefined, scoped to a different sheet, or hidden behind a cycle
  // already on the expansion stack) is a silent skip — same policy as
  // unknown sheet qualifiers and out-of-bounds coordinates. On a hit we
  // re-enter `walk()` with the parsed body so cells, ranges, volatility,
  // and nested NameRefs all surface naturally.
  const DefinedName* def = find_name_ref_definition(node, state);
  if (def == nullptr) {
    // An unqualified built-in or host name with no definition is that function as a value
    // (`MAP(A1, INDIRECT)`), so the formula takes on what calling it would.
    const std::string_view name = node.as_name();
    if (node.kind() == parser::NodeKind::NameRef && node.as_name_sheet().empty() &&
        (!names_external_function(name) || state.workbook->find_called_host_function(name) != nullptr)) {
      note_builtin_flags(name, nullptr, state);
    }
    return;
  }
  expand_defined_name(*def, state);
}

void walk_call(const parser::AstNode& node, WalkState& state) {
  const bool in_position_only = state.position_only_call;
  const bool in_formula_only = state.formula_only_call;
  state.position_only_call = false;
  state.formula_only_call = false;
  const CallNameTarget target = call_name_target(node.as_call_name(), state);
  const WalkState::LexicalBinding* const lexical = target.lexical;
  const DefinedName* const defined = target.defined;
  const bool builtin = lexical == nullptr && defined == nullptr;
  const std::uint32_t arity = node.as_call_arity();
  // A reference argument a lambda binds -- the call's own, or a helper's
  // source feeding its callback -- is walked only where it is read as a value.
  DeferredArgs deferred(arity);
  DeferredArgs callback_args;
  const CallbackHelper helper_kind =
      builtin && arity > 0U ? callback_helper_kind(node.as_call_name()) : CallbackHelper::None;
  const bool helper = helper_kind != CallbackHelper::None;
  if (!builtin) {
    for (std::uint32_t i = 0; i < arity; ++i) {
      deferred[i] = bind_arg(node.as_call_arg(i), state);
    }
  } else if (helper) {
    for (std::uint32_t param = 0; param + 1U < arity; ++param) {
      const int source = callback_source_arg(helper_kind, arity, param);
      BoundArg bound = source >= 0 ? bind_arg(node.as_call_arg(static_cast<std::uint32_t>(source)), state) : BoundArg{};
      // The accumulator is the seed reference at the first step and what the callback returned after it.
      bound.dynamic = bound.dynamic || (helper_kind == CallbackHelper::Fold && param == 0U);
      callback_args.push_back(bound);
      if (bound.deferred != nullptr) {
        deferred[static_cast<std::uint32_t>(source)].deferred = bound.deferred;
      }
    }
  }
  for (std::uint32_t i = 0; i < arity; ++i) {
    const parser::AstNode& arg = node.as_call_arg(i);
    // A reference-returning call whose result is only positioned passes
    // that on to the arguments it can return (`ROW(INDEX(A1:A3,2))`).
    const ReferenceUse use = builtin ? reference_arg_use(node, i) : ReferenceUse::kValues;
    const bool carries =
        builtin && (in_position_only || in_formula_only) && is_reference_carrying_arg(node.as_call_name(), i, arity);
    const bool position_only = use == ReferenceUse::kPosition || (in_position_only && carries);
    const bool formula_only = use == ReferenceUse::kFormula || (in_formula_only && carries);
    if (position_only && is_static_reference(arg, state)) {
      continue;
    }
    if (formula_only && is_static_reference(arg, state)) {
      const bool outer = state.observing;
      state.observing = true;
      walk(arg, state);
      state.observing = outer;
      continue;
    }
    if (deferred[i].deferred != nullptr) {
      continue;
    }
    if (builtin && i == 2U && resizes_value_range(node) && leading_value_cells(node, state)) {
      continue;
    }
    const DeferredArgs* bound = (helper && i + 1U == arity) ? &callback_args : nullptr;
    if (builtin && walk_callable_arg(arg, state, bound)) {
      continue;
    }
    walk_deferred_args(bound, 0U, state);
    state.position_only_call = position_only && arg.kind() == parser::NodeKind::Call;
    state.formula_only_call = formula_only && arg.kind() == parser::NodeKind::Call;
    walk(arg, state);
    state.position_only_call = false;
    state.formula_only_call = false;
  }

  // A lexical binding or a visible defined name shadows a built-in name;
  // in particular, a LET-bound `NOW` / `RAND` must not be marked
  // volatile merely because its spelling resembles a built-in.
  if (builtin) {
    note_builtin_flags(node.as_call_name(), &node, state);
    if (resizes_value_range(node)) {
      emit_resized_value_range(node, state);
    }
    if (is_database_function(node.as_call_name())) {
      state.out->has_dynamic_reference = true;
    }
  }
  bool bound = false;
  if (lexical != nullptr) {
    // The binding's own expression was walked where it was bound.
    const WalkState::Producer producer = lexical->producer;
    bound = for_each_lambda(&deferred, state, kInvokeLambda,
                            [&producer](LambdaResolution& run) { resolve_producer(producer, run); });
  } else if (defined != nullptr) {
    // `Name(args)` evaluates the definition, then invokes each lambda it yields; recursive re-entry is blocked by
    // `name_stack`.
    expand_defined_name(*defined, state);
    bound = for_each_lambda(&deferred, state, kInvokeLambda,
                            [defined](LambdaResolution& run) { resolve_named_lambdas(*defined, run); });
  }
  if (!builtin && !bound) {
    walk_deferred_args(&deferred, 0U, state);
  }
}

void walk_let_binding(const parser::AstNode& node, WalkState& state) {
  // LET introduces local names that shadow workbook references inside
  // its body. Walking the binding initialisers is straightforward (they
  // live in the outer scope). The body is descended unconditionally so
  // that `=LET(x, A1, x + B1)` records B1 and `=LET(x, 1, x + RAND())`
  // records the volatile call. Each binding is pushed onto the lexical
  // stack, so a bound name reaching the `NameRef` case shadows a
  // workbook-scoped defined name of the same identifier.
  const std::uint32_t binding_count = node.as_let_binding_count();
  const WalkState::EnvFrame* const outer = state.env;
  for (std::uint32_t i = 0; i < binding_count; ++i) {
    WalkState::LexicalBinding binding = let_binding(node, i, state);
    if (binding.deferred == nullptr) {
      walk(node.as_let_binding_expr(i), state);
    }
    push_binding(state, binding);
  }
  walk(node.as_let_body(), state);
  state.env = outer;
}

void walk_lambda_call(const parser::AstNode& node, WalkState& state) {
  const parser::AstNode& callee = node.as_lambda_call_callee();
  const std::uint32_t arity = node.as_lambda_call_arity();
  if (parser::is_external_name_call(node)) {
    // Walk arguments as for an unqualified host call.
    note_external_call(callee.as_external_ref_name(), state);
    for (std::uint32_t i = 0; i < arity; ++i) {
      if (!walk_callable_arg(node.as_lambda_call_arg(i), state, nullptr)) {
        walk(node.as_lambda_call_arg(i), state);
      }
    }
    return;
  }
  const auto arg_at = [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_lambda_call_arg(i); };
  const DeferredArgs deferred = argument_footprints(arity, arg_at, state);
  // A directly-invoked LAMBDA's body is walked as invoked below; any other callee is evaluated first: a name, a
  // nested call (currying, `LAMBDA(x, LAMBDA(y, x+y))(3)(4)`) or a LET. `(f)(5)` calls what the name denotes, a
  // LET or LAMBDA binding first, as `f(5)` does.
  if (callee.kind() != parser::NodeKind::Lambda) {
    walk(callee, state);
  }
  const bool bound = for_each_lambda(&deferred, state, kInvokeLambda,
                                     [&callee](LambdaResolution& run) { resolve_lambdas(callee, run); });
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (deferred[i].deferred == nullptr) {
      walk(node.as_lambda_call_arg(i), state);
    } else if (!bound) {
      walk(*deferred[i].deferred, state);
    }
  }
}

void walk(const parser::AstNode& node, WalkState& state) {
  switch (node.kind()) {
    case parser::NodeKind::Literal:
    case parser::NodeKind::ErrorLiteral:
    case parser::NodeKind::ErrorPlaceholder:
      return;

    // A cross-workbook reference reads a cache attached to the workbook,
    // never a cell of it, so it contributes no edge to the dependency
    // graph. The cache changes only when the file is reloaded, which
    // rebuilds the graph anyway. `[0]!Name` is this workbook's own name.
    case parser::NodeKind::ExternalRef:
      if (const DefinedName* def = find_name_ref_definition(node, state); def != nullptr) {
        expand_defined_name(*def, state);
      }
      return;

    case parser::NodeKind::Ref:
      walk_ref(node, state);
      return;

    case parser::NodeKind::SpillRef:
      walk_spill_ref(node, state);
      return;

    case parser::NodeKind::Ref3D:
      walk_ref3d(node, state);
      return;

    case parser::NodeKind::StructuredRef:
      walk_structured_ref(node, state);
      return;

    case parser::NodeKind::NameRef:
      walk_name_ref(node, state);
      return;

    case parser::NodeKind::UnaryOp:
      walk(node.as_unary_operand(), state);
      return;

    case parser::NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        walk(node.as_binary_operand(i), state);
      }
      return;

    case parser::NodeKind::RangeOp:
      walk_range_op(node, state);
      return;

    case parser::NodeKind::UnionOp: {
      const std::uint32_t arity = node.as_union_arity();
      for (std::uint32_t i = 0; i < arity; ++i) {
        walk(node.as_union_child(i), state);
      }
      return;
    }

    case parser::NodeKind::IntersectOp:
      // A spill operand intersects over the spill's current shape: read at run time, not volatile.
      (void)dynamic_aware_footprint(node, state);
      walk(node.as_intersect_lhs(), state);
      walk(node.as_intersect_rhs(), state);
      return;

    case parser::NodeKind::ImplicitIntersection:
      walk(node.as_implicit_intersection_operand(), state);
      return;

    case parser::NodeKind::Call:
      walk_call(node, state);
      return;

    case parser::NodeKind::ArrayLiteral: {
      const std::uint32_t rows = node.as_array_rows();
      const std::uint32_t cols = node.as_array_cols();
      for (std::uint32_t r = 0; r < rows; ++r) {
        for (std::uint32_t c = 0; c < cols; ++c) {
          walk(node.as_array_element(r, c), state);
        }
      }
      return;
    }

    case parser::NodeKind::Lambda:
      // A lambda value's body runs wherever the value is called, which the
      // walk cannot follow, so it contributes no dependencies: only the
      // host-call facts, which must hold however the call is reached.
      scan_lambda_value(node, state);
      return;

    case parser::NodeKind::LetBinding:
      walk_let_binding(node, state);
      return;

    case parser::NodeKind::LambdaCall:
      walk_lambda_call(node, state);
      return;
  }
}

}  // namespace

std::string name_record_key(std::string_view spelling) {
  std::optional<std::string> wide = sheet_names::wide_key(spelling);
  return wide ? std::move(*wide) : std::string(spelling);
}

ExtractedDeps extract_deps(const parser::AstNode& node, CellNodeId formula_cell, const Workbook& workbook) {
  ExtractedDeps deps;
  // Whether a call names a built-in or a bound name depends on the book's host.
  const ScopedEvalProfile profile_scope(workbook.excel_profile(), workbook.text_index_unit());
  const DefinedNameTable::BodyReadScope reading(workbook.defined_name_table());
  WalkState state{&deps,
                  {},
                  formula_cell.sheet_id,
                  formula_cell.row,
                  formula_cell.col,
                  formula_cell.sheet_id,
                  &workbook,
                  {},
                  nullptr,
                  {},
                  {}};
  walk(node, state);
  deps.calls_external_name = state.calls_external_name;
  deps.calls_getpivotdata = state.calls_getpivotdata;
  deps.host_thread_affine = state.host_thread_affine;
  const bool cut_short = state.body_opens >= kBodyOpenBudget;
  deps.is_volatile = deps.is_volatile || state.host_recalc_always || cut_short;
  deps.has_dynamic_reference = deps.has_dynamic_reference || cut_short;
  return deps;
}

}  // namespace formulon::eval
