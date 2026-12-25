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
#include "parser/reference.h"
#include "sheet.h"
#include "sheet_name.h"
#include "table.h"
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
  struct LexicalBinding {
    // AST names are interned in the arena that owns the formula (or the name
    // table's kept body), so the binding can borrow the view for the duration
    // of this walk.
    std::string_view name;
    const parser::AstNode* lambda = nullptr;
    /// The reference a LET initialiser can name; empty for LAMBDA parameters
    /// and for initialisers that are not references.
    std::optional<Footprint> footprint;
    /// A reference written in the formula that this name binds, left unwalked:
    /// a value use of the name walks it, a position-only use (`ROW(r)`) does
    /// not, exactly as for the reference written in place.
    const parser::AstNode* deferred = nullptr;
    /// The defined name this LET name is bound to when that name is a LAMBDA, which a call of the LET name invokes.
    const DefinedName* named_lambda = nullptr;
    /// Whether what the name binds reaches a spill reference, whose box only the run time knows.
    bool spill = false;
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
  /// The formula cell's row, which a `[#This Row]` reference reads.
  std::uint32_t current_row;
  // Scope unqualified defined names resolve in: the formula's own sheet,
  // or the owning sheet while a sheet-local name's body is expanded.
  std::uint16_t name_scope_sheet_id;
  const Workbook* workbook;
  std::vector<const DefinedName*> name_stack;
  /// The innermost LET / LAMBDA binding in scope; nullptr at a formula's top and inside a defined name's body.
  const EnvFrame* env = nullptr;
  std::deque<EnvFrame> env_arena;
  std::vector<const parser::AstNode*> lambda_stack;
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
  /// Set when a footprint walk meets a spill reference: the rectangle follows the spill's current shape.
  bool footprint_met_spill = false;
};

// A call spelled as a built-in calls the built-in, never a LET, LAMBDA or
// defined name of the same spelling.
bool call_binds_name(std::string_view name) {
  return resolve_builtin_function_name(strip_future_prefix(name)) == nullptr;
}

const WalkState::LexicalBinding* lookup_lexical(std::string_view name, const WalkState& state) {
  for (const WalkState::EnvFrame* frame = state.env; frame != nullptr; frame = frame->parent) {
    if (strings::case_insensitive_eq(frame->binding.name, name)) {
      return &frame->binding;
    }
  }
  return nullptr;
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

void record_name_key(WalkState& state, std::int32_t scope, std::string_view name) {
  NameRefKey key{scope, name_record_key(name)};
  std::vector<NameRefKey>& names = state.out->names;
  if (std::find(names.begin(), names.end(), key) == names.end()) {
    names.push_back(std::move(key));
  }
}

// Records a lookup of table `table_name`; an implicit (empty) table name records nothing.
void record_table_key(WalkState& state, std::string_view table_name) {
  if (table_name.empty()) {
    return;
  }
  std::string key = name_record_key(table_name);
  std::vector<std::string>& tables = state.out->tables;
  if (std::find(tables.begin(), tables.end(), key) == tables.end()) {
    tables.push_back(std::move(key));
  }
}

// Records a lookup in `scope` that falls back to the workbook scope.
void record_scoped_name_lookup(WalkState& state, std::int32_t scope, std::string_view name) {
  record_name_key(state, scope, name);
  record_name_key(state, NameRefKey::kBookScope, name);
}

// The definition a `NameRef` denotes: `Sheet1!Name` in Sheet1's scope, an
// unqualified name in the formula's own. Records the lookup, hit or miss.
const DefinedName* find_name_ref_definition(const parser::AstNode& name_ref, WalkState& state) {
  if (name_ref.kind() == parser::NodeKind::ExternalRef) {
    // Only `[0]!Name` names a definition of this workbook.
    if (!parser::is_self_book_name_ref(name_ref)) {
      return nullptr;
    }
    record_name_key(state, NameRefKey::kAnyScope, name_ref.as_external_ref_name());
    return find_self_book_defined_name(*state.workbook, name_ref.as_external_ref_name());
  }
  const std::string_view sheet = name_ref.as_name_sheet();
  if (!sheet.empty()) {
    const std::size_t sheet_id = state.workbook->sheet_index_by_name(sheet);
    if (sheet_id >= state.workbook->sheet_count()) {
      return nullptr;
    }
    record_scoped_name_lookup(state, static_cast<std::int32_t>(sheet_id), name_ref.as_name());
    return find_defined_name(*state.workbook, static_cast<std::uint16_t>(sheet_id), name_ref.as_name());
  }
  record_scoped_name_lookup(state, state.name_scope_sheet_id, name_ref.as_name());
  return find_defined_name(*state.workbook, state.name_scope_sheet_id, name_ref.as_name());
}

// The definition an unqualified call name denotes; records the lookup only on a hit, since a call name that
// resolves to nothing is a built-in or host call on every registration path.
const DefinedName* find_call_name_definition(std::string_view name, WalkState& state) {
  const DefinedName* def = find_defined_name(*state.workbook, state.name_scope_sheet_id, name);
  if (def != nullptr) {
    record_scoped_name_lookup(state, state.name_scope_sheet_id, name);
  }
  return def;
}

bool lambda_is_active(const parser::AstNode* lambda, const WalkState& state) noexcept {
  for (const parser::AstNode* active : state.lambda_stack) {
    if (active == lambda) {
      return true;
    }
  }
  return false;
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
  if (state.observing) {
    if (std::find(state.out->observed.begin(), state.out->observed.end(), range) == state.out->observed.end()) {
      state.out->observed.push_back(range);
    }
    return;
  }
  if (std::find(state.out->range_deps.begin(), state.out->range_deps.end(), range) == state.out->range_deps.end()) {
    state.out->range_deps.push_back(range);
  }
}

void add_three_d_span_dep(WalkState& state, std::size_t sheet_first, std::size_t sheet_last) {
  // A formula reader's per-sheet rectangles are observed; inserting a sheet into its span is no edit to them.
  if (state.observing || sheet_first >= kRangeNodeSheetId || sheet_last >= kRangeNodeSheetId) {
    return;
  }
  const ThreeDSheetSpanDependency span{static_cast<std::uint16_t>(sheet_first), static_cast<std::uint16_t>(sheet_last)};
  if (std::find(state.out->three_d_spans.begin(), state.out->three_d_spans.end(), span) ==
      state.out->three_d_spans.end()) {
    state.out->three_d_spans.push_back(span);
  }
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
  // Mismatched qualifiers are an evaluator-level #REF!, and a malformed or
  // mixed-axis pair is an evaluator error; statically both are omitted.
  if (const std::optional<Footprint> footprint = pair_footprint(lhs, rhs, state)) {
    emit_rect(state, footprint->sheet_id, footprint->rect);
  }
}

// Forward decl for the recursive walker.
void walk(const parser::AstNode& node, WalkState& state);
void walk_called_lambdas(const parser::AstNode& node, WalkState& state, std::uint32_t calls);

// What a lambda invocation binds to one parameter: the reference argument it leaves unwalked, if any, and the
// rectangle the argument can name, computed in the caller's scope.
struct BoundArg {
  const parser::AstNode* deferred = nullptr;
  std::optional<Footprint> footprint;
  /// The lambda the argument is, inline or through a name, which a call of the parameter invokes.
  const parser::AstNode* lambda = nullptr;
  /// The named LAMBDA the argument stands for, likewise.
  const DefinedName* named_lambda = nullptr;
  /// Whether the argument's footprint walk met a spill reference.
  bool spill = false;
};

// The lexical binding a lambda parameter named `name` takes from `bound` (nullptr: no argument passed).
WalkState::LexicalBinding param_binding(std::string_view name, const BoundArg* bound) {
  if (bound == nullptr) {
    return WalkState::LexicalBinding{name, nullptr, std::nullopt, nullptr};
  }
  return WalkState::LexicalBinding{name,        bound->lambda, bound->footprint, bound->deferred, bound->named_lambda,
                                   bound->spill};
}

// Per-parameter arguments of a lambda invocation.
using DeferredArgs = std::vector<BoundArg>;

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

// Walks a LAMBDA body as an *invoked* body. Parameter names are pushed
// onto the shadow stack for the duration so a parameter that collides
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
void walk_invoked_lambda_body(const parser::AstNode& lambda, WalkState& state, const DeferredArgs* args) {
  if (lambda_is_active(&lambda, state)) {
    walk_deferred_args(args, 0U, state);
    return;
  }
  state.lambda_stack.push_back(&lambda);
  const WalkState::EnvFrame* const outer = state.env;
  const std::uint32_t param_count = lambda.as_lambda_param_count();
  for (std::uint32_t i = 0; i < param_count; ++i) {
    const BoundArg* bound = (args != nullptr && i < args->size()) ? &(*args)[i] : nullptr;
    push_binding(state, param_binding(lambda.as_lambda_param(i), bound));
  }
  walk(lambda.as_lambda_body(), state);
  state.env = outer;
  state.lambda_stack.pop_back();
  walk_deferred_args(args, param_count, state);
}

// Walks a lambda value's body as an invoked one into a scratch result, so
// only the facts kept on `state` itself survive.
void scan_lambda_value(const parser::AstNode& lambda, WalkState& state) {
  ExtractedDeps scratch;
  std::unordered_set<CellNodeId, CellNodeIdHash> scratch_seen;
  ExtractedDeps* const out = state.out;
  state.out = &scratch;
  state.seen.swap(scratch_seen);
  walk_invoked_lambda_body(lambda, state, nullptr);
  state.seen.swap(scratch_seen);
  state.out = out;
}

/// State `enter_defined_name_body` replaces and `leave_defined_name_body`
/// restores.
struct DefinedNameFrame {
  const WalkState::EnvFrame* saved_env = nullptr;
  std::uint16_t saved_scope = 0;
};

/// Returns `def`'s parsed body, kept by the workbook's name table, with the
/// name stack, scope and lexical shadow stack set for the walk. A
/// cyclic (`Loop = Loop + 1`, `A = B; B = A`), empty or unparseable body
/// yields nullptr with the state untouched: a silent skip, no volatility flag
/// and no diagnostic, like unknown sheets and out-of-bounds coordinates. A
/// non-null result must be paired with `leave_defined_name_body`.
const parser::AstNode* enter_defined_name_body(const DefinedName& def, WalkState& state, DefinedNameFrame& frame) {
  // Cycle detection by definition identity: a mixed-case re-entry
  // (`Foo` -> `=foo+1`) resolves to the same entry, while `Sheet1!X` naming
  // `Sheet2!X` reaches a different one.
  for (const DefinedName* active : state.name_stack) {
    if (active == &def) {
      return nullptr;
    }
  }

  const parser::AstNode* root = state.workbook->defined_name_table().parsed_body(def, &parse_name_body);
  if (root == nullptr) {
    return nullptr;  // Empty or unparseable (or valid-prefix-plus-garbage) formula: skip.
  }

  // Defined-name evaluation clears the caller's lexical NameEnv. Keep the
  // extractor's lexical shadow stack isolated for the same reason: a LET
  // binding at the call site must not hide a workbook name referenced by the
  // definition body.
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

// Expands a defined-name reference, recursing into its body through the
// shared `walk()`.
void expand_defined_name(const DefinedName& def, WalkState& state, bool invoked, const DeferredArgs* args = nullptr) {
  bool bound = false;
  DefinedNameFrame frame;
  if (const parser::AstNode* body = enter_defined_name_body(def, state, frame)) {
    const parser::AstNode& root = *body;
    if (invoked && root.kind() == parser::NodeKind::Lambda) {
      bound = true;
      // A direct defined-name LAMBDA body is evaluated by a call, so descend
      // into it with parameter names shadowing workbook names. A bare NameRef
      // to the same definition remains a lambda value and must not invent
      // dependencies from its body.
      walk_invoked_lambda_body(root, state, args);
    } else if (invoked && is_defined_name_ref(root)) {
      // Preserve the common alias shape (`Alias = NamedLambda`) without
      // repeatedly walking the lambda body. Any non-defined alias is handled
      // by the ordinary NameRef walker and contributes no static deps.
      const DefinedName* aliased = find_name_ref_definition(root, state);
      if (aliased != nullptr) {
        bound = true;
        expand_defined_name(*aliased, state, /*invoked=*/true, args);
      } else {
        walk(root, state);
      }
    } else {
      walk(root, state);
      if (invoked) {
        // A body that yields a lambda through a LET or a branch: the call invokes that lambda.
        walk_called_lambdas(root, state, 1U);
      }
    }
    leave_defined_name_body(state, frame);
  }
  if (!bound) {
    walk_deferred_args(args, 0U, state);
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
      const std::string_view name = node.as_call_name();
      return call_binds_name(name) &&
             (lookup_lexical(name, state) != nullptr || find_call_name_definition(name, state) != nullptr);
    }
    default:
      return false;
  }
}

// A builtin can use a lambda argument only by calling it (MAP, BYROW, REDUCE,
// GROUPBY, ...), so a lambda written inline, bound by LET or named by a defined
// name is walked as an invoked body. Returns false for any other argument.
bool walk_callable_arg(const parser::AstNode& arg, WalkState& state, const DeferredArgs* args) {
  if (arg.kind() == parser::NodeKind::Lambda) {
    walk_invoked_lambda_body(arg, state, args);
    return true;
  }
  if (arg.kind() != parser::NodeKind::NameRef && arg.kind() != parser::NodeKind::ExternalRef &&
      may_yield_lambda(arg, state)) {
    // The lambda a LET body or a call yields is invoked as an inline one is.
    walk(arg, state);
    walk_called_lambdas(arg, state, 1U);
    walk_deferred_args(args, 0U, state);
    return true;
  }
  if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(arg, state); lexical != nullptr) {
    if (lexical->lambda != nullptr) {
      walk_invoked_lambda_body(*lexical->lambda, state, args);
      return true;
    }
    if (lexical->named_lambda != nullptr) {
      expand_defined_name(*lexical->named_lambda, state, /*invoked=*/true, args);
      return true;
    }
    return false;
  }
  if (!is_defined_name_ref(arg)) {
    return false;
  }
  const DefinedName* def = find_name_ref_definition(arg, state);
  if (def == nullptr) {
    return false;
  }
  // A definition that is not a LAMBDA walks exactly as a non-invoked one.
  expand_defined_name(*def, state, /*invoked=*/true, args);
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

// Unions two footprints the way `:` composes its endpoints: two qualified
// sheets must agree, and a bare side takes the other side's sheet.
std::optional<Footprint> union_footprints(const Footprint& a, const Footprint& b) {
  if (a.sheet_explicit && b.sheet_explicit && a.sheet_id != b.sheet_id) {
    return std::nullopt;
  }
  Footprint out;
  out.sheet_explicit = a.sheet_explicit || b.sheet_explicit;
  out.sheet_id = a.sheet_explicit ? a.sheet_id : b.sheet_id;
  out.rect.row_first = std::min(a.rect.row_first, b.rect.row_first);
  out.rect.row_last = std::max(a.rect.row_last, b.rect.row_last);
  out.rect.col_first = std::min(a.rect.col_first, b.rect.col_first);
  out.rect.col_last = std::max(a.rect.col_last, b.rect.col_last);
  out.rect.whole_axis = a.rect.whole_axis || b.rect.whole_axis;
  return out;
}

// The rectangle common to two footprints, as ` ` intersects its operands; nothing when they do not overlap.
std::optional<Footprint> intersect_footprints(const Footprint& a, const Footprint& b) {
  if (a.sheet_explicit && b.sheet_explicit && a.sheet_id != b.sheet_id) {
    return std::nullopt;
  }
  Footprint out;
  out.sheet_explicit = a.sheet_explicit || b.sheet_explicit;
  out.sheet_id = a.sheet_explicit ? a.sheet_id : b.sheet_id;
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

// Folds `part` into the running union `acc`; false when the two cannot be joined.
bool fold_footprint(std::optional<Footprint>& acc, const Footprint& part) {
  acc = acc ? union_footprints(*acc, part) : std::optional<Footprint>(part);
  return acc.has_value();
}

std::optional<Footprint> reference_footprint(const parser::AstNode& node, WalkState& state);
WalkState::LexicalBinding let_binding(const parser::AstNode& let, std::uint32_t index, WalkState& state);

// The footprint of a lambda's result with each parameter bound to the
// footprint in `params`; nothing while the same lambda is already open.
std::optional<Footprint> lambda_result_footprint(const parser::AstNode& lambda, const DeferredArgs& params,
                                                 WalkState& state) {
  if (lambda_is_active(&lambda, state)) {
    state.footprint_reentered = true;
    return std::nullopt;
  }
  state.lambda_stack.push_back(&lambda);
  const WalkState::EnvFrame* const outer = state.env;
  for (std::uint32_t i = 0; i < lambda.as_lambda_param_count(); ++i) {
    push_binding(state, param_binding(lambda.as_lambda_param(i), i < params.size() ? &params[i] : nullptr));
  }
  std::optional<Footprint> out = reference_footprint(lambda.as_lambda_body(), state);
  state.env = outer;
  state.lambda_stack.pop_back();
  return out;
}

// The footprint of calling defined name `def` with `params`: its LAMBDA body's
// result, through an alias chain; the name stack bounds a recursive definition.
std::optional<Footprint> named_lambda_footprint(const DefinedName& def, const DeferredArgs& params, WalkState& state) {
  if (std::find(state.name_stack.begin(), state.name_stack.end(), &def) != state.name_stack.end()) {
    state.footprint_reentered = true;
    return std::nullopt;
  }
  std::optional<Footprint> out;
  DefinedNameFrame frame;
  if (const parser::AstNode* body = enter_defined_name_body(def, state, frame)) {
    if (body->kind() == parser::NodeKind::Lambda) {
      out = lambda_result_footprint(*body, params, state);
    } else if (is_defined_name_ref(*body)) {
      if (const DefinedName* aliased = find_name_ref_definition(*body, state); aliased != nullptr) {
        out = named_lambda_footprint(*aliased, params, state);
      }
    }
    leave_defined_name_body(state, frame);
  }
  return out;
}

BoundArg bind_arg(const parser::AstNode& arg, WalkState& state);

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

// The footprint of a reference-returning call: the union over every argument
// that can be the returned reference. Literal arguments name no reference
// (the `:` fails if one is picked) and are skipped. A trim returns a part of
// its first argument; a call of a LET-bound or defined LAMBDA, its body's result.
std::optional<Footprint> call_footprint(const parser::AstNode& node, WalkState& state) {
  const std::string_view name = node.as_call_name();
  const std::uint32_t arity = node.as_call_arity();
  if (call_binds_name(name)) {
    const auto arg_at = [&node](std::uint32_t i) -> const parser::AstNode& { return node.as_call_arg(i); };
    if (const WalkState::LexicalBinding* lexical = lookup_lexical(name, state); lexical != nullptr) {
      if (lexical->lambda != nullptr) {
        return lambda_result_footprint(*lexical->lambda, argument_footprints(arity, arg_at, state), state);
      }
      if (lexical->named_lambda != nullptr) {
        return named_lambda_footprint(*lexical->named_lambda, argument_footprints(arity, arg_at, state), state);
      }
      return std::nullopt;
    }
    if (const DefinedName* def = find_call_name_definition(name, state); def != nullptr) {
      return named_lambda_footprint(*def, argument_footprints(arity, arg_at, state), state);
    }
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
    const bool outer_reentered = state.footprint_reentered;
    state.footprint_reentered = false;
    const std::optional<Footprint> part = reference_footprint(arg, state);
    const bool reentered = state.footprint_reentered;
    state.footprint_reentered = outer_reentered;
    if (!part && reentered) {
      continue;
    }
    if (!part) {
      return std::nullopt;
    }
    if (!fold_footprint(acc, *part)) {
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
        if (!fold_footprint(acc, *part)) {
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
        state.footprint_met_spill = state.footprint_met_spill || lexical->spill;
        return lexical->footprint;
      }
      const DefinedName* def = find_name_ref_definition(node, state);
      if (def == nullptr) {
        return std::nullopt;
      }
      std::optional<Footprint> out;
      DefinedNameFrame frame;
      if (const parser::AstNode* body = enter_defined_name_body(*def, state, frame)) {
        out = reference_footprint(*body, state);
        leave_defined_name_body(state, frame);
      }
      return out;
    }

    case parser::NodeKind::Call:
      return call_footprint(node, state);

    case parser::NodeKind::SpillRef:
      state.footprint_met_spill = true;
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
      const WalkState::EnvFrame* const outer = state.env;
      for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
        push_binding(state, let_binding(node, i, state));
      }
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
      if (callee.kind() == parser::NodeKind::Lambda) {
        return lambda_result_footprint(callee, argument_footprints(node.as_lambda_call_arity(), arg_at, state), state);
      }
      if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(callee, state); lexical != nullptr) {
        if (lexical->lambda != nullptr) {
          return lambda_result_footprint(*lexical->lambda,
                                         argument_footprints(node.as_lambda_call_arity(), arg_at, state), state);
        }
        if (lexical->named_lambda != nullptr) {
          return named_lambda_footprint(*lexical->named_lambda,
                                        argument_footprints(node.as_lambda_call_arity(), arg_at, state), state);
        }
        return std::nullopt;
      }
      if (is_defined_name_ref(callee)) {
        if (const DefinedName* def = find_name_ref_definition(callee, state); def != nullptr) {
          return named_lambda_footprint(*def, argument_footprints(node.as_lambda_call_arity(), arg_at, state), state);
        }
      }
      return std::nullopt;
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
    {"ROW", 0U, ReferenceUse::kPosition, nullptr},
    {"COLUMN", 0U, ReferenceUse::kPosition, nullptr},
    {"ROWS", 0U, ReferenceUse::kPosition, nullptr},
    {"COLUMNS", 0U, ReferenceUse::kPosition, nullptr},
    {"AREAS", 0U, ReferenceUse::kPosition, nullptr},
    {"ISREF", 0U, ReferenceUse::kPosition, nullptr},
    {"SHEET", 0U, ReferenceUse::kPosition, nullptr},
    {"OFFSET", 0U, ReferenceUse::kPosition, nullptr},
    {"CELL", 1U, ReferenceUse::kPosition, &cell_info_is_positional},
    {"ISFORMULA", 0U, ReferenceUse::kFormula, nullptr},
    {"FORMULATEXT", 0U, ReferenceUse::kFormula, nullptr},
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
      if (def == nullptr) {
        return false;
      }
      bool is_static = false;
      DefinedNameFrame frame;
      if (const parser::AstNode* body = enter_defined_name_body(*def, state, frame)) {
        is_static = is_static_reference(*body, state);
        leave_defined_name_body(state, frame);
      }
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

// Whether defined name `def` stands for a LAMBDA, directly or through an alias chain.
bool defined_name_is_lambda(const DefinedName& def, WalkState& state) {
  bool out = false;
  DefinedNameFrame frame;
  if (const parser::AstNode* body = enter_defined_name_body(def, state, frame)) {
    if (body->kind() == parser::NodeKind::Lambda) {
      out = true;
    } else if (is_defined_name_ref(*body)) {
      const DefinedName* aliased = find_name_ref_definition(*body, state);
      out = aliased != nullptr && defined_name_is_lambda(*aliased, state);
    }
    leave_defined_name_body(state, frame);
  }
  return out;
}

// What binding `expr` to a name records: the reference left unwalked, the
// rectangle it can name, and the lambda it holds (written inline or through a
// bound name) or the named LAMBDA it stands for.
BoundArg bind_arg(const parser::AstNode& expr, WalkState& state) {
  const bool outer_spill = state.footprint_met_spill;
  state.footprint_met_spill = false;
  BoundArg out{deferrable_reference(expr, state), reference_footprint(expr, state)};
  out.spill = state.footprint_met_spill;
  state.footprint_met_spill = outer_spill;
  if (expr.kind() == parser::NodeKind::Lambda) {
    out.lambda = &expr;
  } else if (const WalkState::LexicalBinding* prior = lookup_unqualified_lexical(expr, state); prior != nullptr) {
    out.lambda = prior->lambda;
    out.named_lambda = prior->named_lambda;
  } else if (is_defined_name_ref(expr)) {
    const DefinedName* def = find_name_ref_definition(expr, state);
    if (def != nullptr && defined_name_is_lambda(*def, state)) {
      out.named_lambda = def;
    }
  }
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

// SUMIF / AVERAGEIF read their value range from its top-left cell in the
// criteria range's shape, whatever the value range's own size. Static
// references give that rectangle exactly; a computed one may sit anywhere in
// its footprint, so the rectangle grows from every possible top-left. A
// one-wide whole-axis value range is read for its leading cells when the
// criteria range is fixed, and otherwise walked whole. A whole-axis criteria
// range resizes to its populated length, which no static extent bounds short
// of the sheet: the formula reads that part dynamically instead.
void emit_resized_value_range(const parser::AstNode& call, WalkState& state) {
  if (const std::optional<Footprint> lead = leading_value_cells(call, state)) {
    emit_rect(state, lead->sheet_id, lead->rect);
    return;
  }
  const parser::AstNode& criteria_arg = call.as_call_arg(0);
  const parser::AstNode& value_arg = call.as_call_arg(2);
  const std::optional<Footprint> criteria = reference_footprint(criteria_arg, state);
  const std::optional<Footprint> values = reference_footprint(value_arg, state);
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

bool resizes_value_range(const parser::AstNode& call) {
  const std::string_view bare = strip_future_prefix(call.as_call_name());
  return call.as_call_arity() == 3U &&
         (strings::case_insensitive_eq(bare, "SUMIF") || strings::case_insensitive_eq(bare, "AVERAGEIF"));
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

// `reference_footprint` of a `:` or intersection that also marks its reader as
// resolving the box at run time when the footprint walk meets a spill reference.
std::optional<Footprint> spill_aware_footprint(const parser::AstNode& node, WalkState& state) {
  const bool outer_spill = state.footprint_met_spill;
  state.footprint_met_spill = false;
  std::optional<Footprint> out = reference_footprint(node, state);
  if (state.footprint_met_spill) {
    state.out->has_dynamic_reference = true;
  }
  state.footprint_met_spill = outer_spill;
  return out;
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
  if (const std::optional<Footprint> footprint = spill_aware_footprint(node, state)) {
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
  std::uint16_t sheet_id = state.current_sheet_id;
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
  expand_defined_name(*def, state, /*invoked=*/false);
}

void walk_call(const parser::AstNode& node, WalkState& state) {
  const bool in_position_only = state.position_only_call;
  const bool in_formula_only = state.formula_only_call;
  state.position_only_call = false;
  state.formula_only_call = false;
  const bool binds_name = call_binds_name(node.as_call_name());
  const WalkState::LexicalBinding* lexical = binds_name ? lookup_lexical(node.as_call_name(), state) : nullptr;
  const DefinedName* defined =
      binds_name && lexical == nullptr ? find_call_name_definition(node.as_call_name(), state) : nullptr;
  const bool builtin = lexical == nullptr && defined == nullptr;
  // Read before the arguments are walked: a LET among them grows the stack.
  const parser::AstNode* lexical_lambda = lexical != nullptr ? lexical->lambda : nullptr;
  const DefinedName* lexical_named = lexical != nullptr ? lexical->named_lambda : nullptr;
  const std::uint32_t arity = node.as_call_arity();
  // A reference argument a lambda binds -- the call's own, or a helper's
  // source feeding its callback -- is walked only where it is read as a value.
  DeferredArgs deferred(arity);
  DeferredArgs callback_args;
  const CallbackHelper helper_kind =
      builtin && arity > 0U ? callback_helper_kind(node.as_call_name()) : CallbackHelper::None;
  const bool helper = helper_kind != CallbackHelper::None;
  if (lexical_lambda != nullptr || lexical_named != nullptr || defined != nullptr) {
    for (std::uint32_t i = 0; i < arity; ++i) {
      deferred[i] = bind_arg(node.as_call_arg(i), state);
    }
  } else if (helper) {
    for (std::uint32_t param = 0; param + 1U < arity; ++param) {
      const int source = callback_source_arg(helper_kind, arity, param);
      const BoundArg bound =
          source >= 0 ? bind_arg(node.as_call_arg(static_cast<std::uint32_t>(source)), state) : BoundArg{};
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
  }
  if (lexical != nullptr) {
    if (lexical_lambda != nullptr) {
      walk_invoked_lambda_body(*lexical_lambda, state, &deferred);
    } else if (lexical_named != nullptr) {
      expand_defined_name(*lexical_named, state, /*invoked=*/true, &deferred);
    }
    return;
  }
  if (defined != nullptr) {
    // `Name(args)` is the only call shape for a workbook-defined
    // LAMBDA. Expanding its body once is enough: recursive re-entry is
    // blocked by `name_stack`, which then walks the deferred arguments.
    expand_defined_name(*defined, state, /*invoked=*/true, &deferred);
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

void walk_called_lambda(const parser::AstNode& lambda, WalkState& state, std::uint32_t calls) {
  if (calls == 1U) {
    walk_invoked_lambda_body(lambda, state, nullptr);
    return;
  }
  if (lambda_is_active(&lambda, state)) {
    return;
  }
  state.lambda_stack.push_back(&lambda);
  const WalkState::EnvFrame* const outer = state.env;
  for (std::uint32_t i = 0; i < lambda.as_lambda_param_count(); ++i) {
    push_binding(state, param_binding(lambda.as_lambda_param(i), nullptr));
  }
  walk_called_lambdas(lambda.as_lambda_body(), state, calls - 1U);
  state.env = outer;
  state.lambda_stack.pop_back();
}

// A defined name's body is searched as an inline callee is, so a body that yields a lambda through a LET or a
// branch is invoked as well as a LAMBDA body.
void walk_called_named_lambda(const DefinedName& def, WalkState& state, std::uint32_t calls) {
  DefinedNameFrame frame;
  if (const parser::AstNode* body = enter_defined_name_body(def, state, frame)) {
    walk_called_lambdas(*body, state, calls);
    leave_defined_name_body(state, frame);
  }
}

void walk_called_binding(const WalkState::LexicalBinding& lexical, WalkState& state, std::uint32_t calls) {
  if (lexical.lambda != nullptr) {
    walk_called_lambda(*lexical.lambda, state, calls);
  } else if (lexical.named_lambda != nullptr) {
    walk_called_named_lambda(*lexical.named_lambda, state, calls);
  }
}

// Walks the bodies of the lambdas a computed callee can evaluate to, which the
// call invokes; `calls` counts the calls applied to the value, so a curried
// lambda's body is searched for the lambda the next call invokes. Every
// branch is followed, so a lambda that is never picked can add reads.
void walk_called_lambdas(const parser::AstNode& node, WalkState& state, std::uint32_t calls) {
  switch (node.kind()) {
    case parser::NodeKind::Lambda:
      walk_called_lambda(node, state, calls);
      return;
    case parser::NodeKind::NameRef:
    case parser::NodeKind::ExternalRef:
      if (const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(node, state); lexical != nullptr) {
        walk_called_binding(*lexical, state, calls);
      } else if (is_defined_name_ref(node)) {
        if (const DefinedName* def = find_name_ref_definition(node, state); def != nullptr) {
          walk_called_named_lambda(*def, state, calls);
        }
      }
      return;
    case parser::NodeKind::LetBinding: {
      const WalkState::EnvFrame* const outer = state.env;
      for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
        push_binding(state, let_binding(node, i, state));
      }
      walk_called_lambdas(node.as_let_body(), state, calls);
      state.env = outer;
      return;
    }
    case parser::NodeKind::LambdaCall:
      if (!parser::is_external_name_call(node)) {
        walk_called_lambdas(node.as_lambda_call_callee(), state, calls + 1U);
      }
      return;
    case parser::NodeKind::Call: {
      const std::string_view name = node.as_call_name();
      if (call_binds_name(name)) {
        if (const WalkState::LexicalBinding* lexical = lookup_lexical(name, state); lexical != nullptr) {
          walk_called_binding(*lexical, state, calls + 1U);
          return;
        }
        if (const DefinedName* def = find_call_name_definition(name, state); def != nullptr) {
          walk_called_named_lambda(*def, state, calls + 1U);
          return;
        }
      }
      // A built-in's result is one of its arguments (`IF`, `CHOOSE`, `INDEX`, ...).
      for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
        walk_called_lambdas(node.as_call_arg(i), state, calls);
      }
      return;
    }
    default:
      return;
  }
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
  DeferredArgs deferred(arity);
  // `(f)(5)` calls what the name denotes, a LET or LAMBDA binding first, as `f(5)` does.
  const WalkState::LexicalBinding* lexical = lookup_unqualified_lexical(callee, state);
  const parser::AstNode* lexical_lambda = lexical != nullptr ? lexical->lambda : nullptr;
  const DefinedName* lexical_named = lexical != nullptr ? lexical->named_lambda : nullptr;
  const DefinedName* def = nullptr;
  if (lexical == nullptr && is_defined_name_ref(callee)) {
    def = find_name_ref_definition(callee, state);
  }
  if (callee.kind() == parser::NodeKind::Lambda || def != nullptr || lexical_lambda != nullptr ||
      lexical_named != nullptr) {
    for (std::uint32_t i = 0; i < arity; ++i) {
      deferred[i] = bind_arg(node.as_lambda_call_arg(i), state);
    }
  }
  if (callee.kind() == parser::NodeKind::Lambda) {
    // Directly-invoked lambda (`=LAMBDA(x, x+A1)(5)`): unlike a bare
    // lambda *value*, the body IS evaluated here, so its cell refs and
    // volatile calls are genuine dependencies that must reach the graph.
    walk_invoked_lambda_body(callee, state, &deferred);
  } else if (lexical_lambda != nullptr) {
    walk_invoked_lambda_body(*lexical_lambda, state, &deferred);
  } else if (lexical_named != nullptr) {
    expand_defined_name(*lexical_named, state, /*invoked=*/true, &deferred);
  } else if (lexical == nullptr && is_defined_name_ref(callee)) {
    // `Sheet1!Fn(5)` / `[0]!Fn(5)` / `(Fn)(5)`: other spellings of `Fn(5)`,
    // which invoke the definition just as the `Call` case does.
    if (def != nullptr) {
      expand_defined_name(*def, state, /*invoked=*/true, &deferred);
    }
  } else {
    // A nested `LambdaCall` (currying, e.g. `LAMBDA(x, LAMBDA(y, x+y))(3)(4)`)
    // or a binding that holds no lambda; an unparenthesised unqualified
    // callee (`=MyLambda(5)`) parses as a `Call`, walked by `walk_call`.
    // Walking generically here recurses back into this same `case` (or into
    // `Lambda`, at the base of the curry chain), which is what still surfaces
    // the chain's embedded refs and volatile calls. The lambdas the callee
    // evaluates to are then walked as invoked.
    walk(callee, state);
    walk_called_lambdas(callee, state, 1U);
  }
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (deferred[i].deferred == nullptr) {
      walk(node.as_lambda_call_arg(i), state);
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
        expand_defined_name(*def, state, /*invoked=*/false);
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
      (void)spill_aware_footprint(node, state);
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
  WalkState state{&deps, {}, formula_cell.sheet_id, formula_cell.row, formula_cell.sheet_id, &workbook, {}, nullptr,
                  {},    {}};
  walk(node, state);
  deps.calls_external_name = state.calls_external_name;
  deps.calls_getpivotdata = state.calls_getpivotdata;
  deps.host_thread_affine = state.host_thread_affine;
  deps.is_volatile = deps.is_volatile || state.host_recalc_always;
  return deps;
}

}  // namespace formulon::eval
