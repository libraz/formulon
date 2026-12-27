#include "eval/builtin_names.h"

#include <cassert>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/special_forms_catalog.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker/dispatch.h"
#include "eval/tree_walker_lazy_table.h"
#include "parser/formula_prefix.h"
#include "parser/func_id_table.h"
#include "parser/parser.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/name_syntax.h"
#include "utils/strings.h"
#include "utils/utf8_length.h"

namespace formulon {
namespace eval {

namespace {

using parser::AstNode;
using parser::NodeKind;

const char* find_in(const char* const* names, std::string_view name) {
  for (const char* const* p = names; p != nullptr && *p != nullptr; ++p) {
    if (strings::case_insensitive_eq(name, *p)) {
      return *p;
    }
  }
  return nullptr;
}

bool builtin_on_current_host(std::string_view name) {
  return resolve_builtin_function_name(name) != nullptr;
}

bool is_qualified_builtin_callee(const AstNode& callee, bool (*is_builtin)(std::string_view)) {
  std::string_view name;
  if (callee.kind() == NodeKind::NameRef && !callee.as_name_sheet().empty()) {
    name = callee.as_name();
  } else if (parser::is_self_book_name_ref(callee)) {
    name = callee.as_external_ref_name();
  } else {
    return false;
  }
  return is_builtin(name);
}

// Whether parameter `index` of the lazy form `name` takes only a reference.
bool takes_only_reference(std::string_view name, std::uint32_t index) {
  const LazyEntry* entry = find_lazy_entry(name);
  return entry != nullptr && param_in_set(entry->ref_params, index);
}

// Built-ins whose arguments come in pairs: a count within the arity range is
// accepted when it equals `also`, or when the count after the first
// `pairs_from` arguments is even. Measured in Excel 365 by entering each
// built-in with every count up to 21.
struct ArgumentPairEntry {
  const char* name;
  std::uint32_t pairs_from;
  std::uint32_t also;
};

constexpr ArgumentPairEntry kArgumentPairs[] = {
    {"AVERAGEIFS", 1U, 0U}, {"COUNTIFS", 0U, 0U}, {"GETPIVOTDATA", 0U, 3U}, {"IFS", 0U, 0U},
    {"MAXIFS", 1U, 0U},     {"MINIFS", 1U, 0U},   {"SORTBY", 1U, 2U},       {"SUMIFS", 1U, 0U},
};

bool takes_argument_count(std::string_view name, std::uint32_t count) {
  std::uint32_t min_arity = 0U;
  std::uint32_t max_arity = 0U;
  if (!builtin_arity(name, &min_arity, &max_arity)) {
    return true;
  }
  if (count < min_arity || count > max_arity) {
    return false;
  }
  for (const ArgumentPairEntry& entry : kArgumentPairs) {
    if (strings::case_insensitive_eq(name, entry.name)) {
      return count == entry.also || (count - entry.pairs_from) % 2U == 0U;
    }
  }
  return true;
}

bool is_reference_expression(const AstNode& node) {
  switch (node.kind()) {
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::SpillRef:
    case NodeKind::LambdaCall:
    case NodeKind::LetBinding:
      return true;
    case NodeKind::ErrorLiteral:
      return node.as_error_literal() == ErrorCode::Ref;
    case NodeKind::ImplicitIntersection:
      return is_reference_expression(node.as_implicit_intersection_operand());
    case NodeKind::RangeOp:
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        if (!is_reference_expression(node.as_range_operand(i))) {
          return false;
        }
      }
      return true;
    case NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        if (!is_reference_expression(node.as_union_child(i))) {
          return false;
        }
      }
      return true;
    case NodeKind::IntersectOp:
      return is_reference_expression(node.as_intersect_lhs()) && is_reference_expression(node.as_intersect_rhs());
    case NodeKind::Call: {
      const std::string name = parser::strip_storage_prefixes(node.as_call_name());
      if (resolve_builtin_function_name(name) == nullptr) {
        return true;
      }
      const LazyEntry* entry = find_lazy_entry(name);
      return entry != nullptr && entry->ref_result != RefResult::kNone;
    }
    default:
      return false;
  }
}

}  // namespace

bool builtin_on_every_host(std::string_view name) {
  return resolve_builtin_function_name(name, ExcelHost::kMac365) != nullptr &&
         resolve_builtin_function_name(name, ExcelHost::kWin365) != nullptr;
}

const char* resolve_builtin_function_name(std::string_view name, ExcelHost host) {
  if (const FunctionDef* def = default_registry().lookup(name); def != nullptr && present_on_host(*def, host)) {
    return def->canonical_name.data();
  }
  if (const char* lazy = find_in(lazy_form_names(), name); lazy != nullptr) {
    return lazy;
  }
  return find_in(parser_special_form_names(), name);
}

const char* resolve_builtin_function_name(std::string_view name) {
  assert(eval_profile_scope_active());
  return resolve_builtin_function_name(name, current_eval_profile().host);
}

bool call_binds_name(std::string_view name) {
  return resolve_builtin_function_name(strip_future_prefix(name)) == nullptr;
}

const char* entered_builtin_spelling(std::string_view name) {
  const char* canonical = resolve_builtin_function_name(name);
  return canonical != nullptr && std::string_view(canonical) == "JIS" ? "DBCS" : canonical;
}

bool builtin_arity(std::string_view name, ExcelHost host, std::uint32_t* min_arity, std::uint32_t* max_arity) {
  if (find_lazy_arity(name, min_arity, max_arity)) {
    return true;
  }
  if (const FunctionDef* def = default_registry().lookup(name); def != nullptr && present_on_host(*def, host)) {
    *min_arity = def->min_arity;
    *max_arity = def->max_arity;
    return true;
  }
  return find_special_form_arity(name, min_arity, max_arity);
}

bool builtin_arity(std::string_view name, std::uint32_t* min_arity, std::uint32_t* max_arity) {
  assert(eval_profile_scope_active());
  return builtin_arity(name, current_eval_profile().host, min_arity, max_arity);
}

namespace {

const AstNode* find_qualified_builtin_call_in(const AstNode& root, bool (*is_builtin)(std::string_view)) {
  switch (root.kind()) {
    case NodeKind::Literal:
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      return nullptr;
    case NodeKind::LambdaCall: {
      const AstNode& callee = root.as_lambda_call_callee();
      if (is_qualified_builtin_callee(callee, is_builtin)) {
        return &callee;
      }
      break;
    }
    default:
      break;
  }

  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_qualified_builtin_call_in(child, is_builtin);
    return hit != nullptr;
  });
  return hit;
}

}  // namespace

const AstNode* find_qualified_builtin_call(const AstNode& root) {
  return find_qualified_builtin_call_in(root, &builtin_on_current_host);
}

const AstNode* find_non_reference_argument(const AstNode& root) {
  if (root.kind() == NodeKind::Call) {
    const std::string name = parser::strip_storage_prefixes(root.as_call_name());
    for (std::uint32_t i = 0; i < root.as_call_arity(); ++i) {
      const AstNode& arg = root.as_call_arg(i);
      if (takes_only_reference(name, i) && !is_reference_expression(arg)) {
        return &arg;
      }
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_non_reference_argument(child);
    return hit != nullptr;
  });
  return hit;
}

namespace {

// An unqualified NameRef naming a LET / LAMBDA binding in `bound`.
bool is_bound_name_ref(const AstNode& node, const std::vector<std::string_view>& bound) {
  if (node.kind() != NodeKind::NameRef || !node.as_name_sheet().empty()) {
    return false;
  }
  for (const std::string_view b : bound) {
    if (sheet_names::wide_equal(b, node.as_name())) {
      return true;
    }
  }
  return false;
}

// Where a scoped scan looks: the `:` endpoints, or the callee of each value call (`(Fn)(1)`).
enum class OperandSite : std::uint8_t { kRangeEndpoint, kCallee };

// The first operand at `site` in `root` that `hit_at` takes, with the LET / LAMBDA names in scope in `bound`.
template <typename Hit>
const AstNode* find_operand_in(const AstNode& root, OperandSite site, std::vector<std::string_view>& bound,
                               const Hit& hit_at) {
  const std::size_t depth = bound.size();
  if (root.kind() == NodeKind::LetBinding) {
    const AstNode* hit = nullptr;
    for (std::uint32_t i = 0; hit == nullptr && i < root.as_let_binding_count(); ++i) {
      hit = find_operand_in(root.as_let_binding_expr(i), site, bound, hit_at);
      bound.push_back(root.as_let_binding_name(i));
    }
    if (hit == nullptr) {
      hit = find_operand_in(root.as_let_body(), site, bound, hit_at);
    }
    bound.resize(depth);
    return hit;
  }
  if (root.kind() == NodeKind::Lambda) {
    for (std::uint32_t i = 0; i < root.as_lambda_param_count(); ++i) {
      bound.push_back(root.as_lambda_param(i));
    }
    const AstNode* hit = find_operand_in(root.as_lambda_body(), site, bound, hit_at);
    bound.resize(depth);
    return hit;
  }
  if (site == OperandSite::kCallee && root.kind() == NodeKind::LambdaCall &&
      hit_at(root.as_lambda_call_callee(), bound)) {
    return &root.as_lambda_call_callee();
  }
  if (site == OperandSite::kRangeEndpoint && root.kind() == NodeKind::RangeOp) {
    for (std::uint32_t i = 0; i < root.as_range_arity(); ++i) {
      const AstNode& endpoint = root.as_range_operand(i);
      if (hit_at(endpoint, bound)) {
        return &endpoint;
      }
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_operand_in(child, site, bound, hit_at);
    return hit != nullptr;
  });
  return hit;
}

}  // namespace

const AstNode* find_non_reference_range_endpoint(const AstNode& root) {
  std::vector<std::string_view> bound;
  return find_operand_in(
      root, OperandSite::kRangeEndpoint, bound,
      [](const AstNode& endpoint, const std::vector<std::string_view>&) { return !is_reference_expression(endpoint); });
}

namespace {

// The first operand at `site` that is an unqualified name spelling a built-in, taken by no binding in scope and no
// visible defined name.
const AstNode* find_builtin_name_at(const AstNode& root, OperandSite site, NameDefined defined, const void* ctx) {
  std::vector<std::string_view> bound;
  return find_operand_in(root, site, bound, [&](const AstNode& operand, const std::vector<std::string_view>& names) {
    return operand.kind() == NodeKind::NameRef && operand.as_name_sheet().empty() &&
           !is_bound_name_ref(operand, names) && resolve_builtin_function_name(operand.as_name()) != nullptr &&
           !defined(ctx, operand.as_name());
  });
}

}  // namespace

const AstNode* find_builtin_name_range_endpoint(const AstNode& root, NameDefined defined, const void* ctx) {
  return find_builtin_name_at(root, OperandSite::kRangeEndpoint, defined, ctx);
}

const AstNode* find_builtin_name_callee(const AstNode& root, NameDefined defined, const void* ctx) {
  return find_builtin_name_at(root, OperandSite::kCallee, defined, ctx);
}

const AstNode* find_wrong_arity_call(const AstNode& root) {
  if (root.kind() == NodeKind::Call) {
    const std::uint32_t count = root.as_call_arity();
    if (count > kMaxCallArguments ||
        !takes_argument_count(parser::strip_storage_prefixes(root.as_call_name()), count)) {
      return &root;
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_wrong_arity_call(child);
    return hit != nullptr;
  });
  return hit;
}

const AstNode* find_refused_error_literal(const AstNode& root) {
  if (root.kind() == NodeKind::ErrorLiteral) {
    switch (root.as_error_literal()) {
      case ErrorCode::Calc:
      case ErrorCode::Spill:
      case ErrorCode::Field:
      case ErrorCode::Blocked:
      case ErrorCode::Connect:
      case ErrorCode::Busy:
      case ErrorCode::Unknown:
        return &root;
      default:
        break;
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_refused_error_literal(child);
    return hit != nullptr;
  });
  return hit;
}

bool builtin_returns_reference(std::string_view name) {
  const LazyEntry* entry = find_lazy_entry(name);
  return entry != nullptr && entry->ref_result != RefResult::kNone;
}

std::uint16_t builtin_entry_number_format(std::string_view name) {
  struct Origin {
    std::string_view name;
    std::uint16_t num_fmt_id;
  };
  static constexpr Origin kOrigins[] = {{"DATE", 14U}, {"NOW", 22U}, {"TIME", 18U}, {"TODAY", 14U}};
  for (const Origin& origin : kOrigins) {
    if (strings::case_insensitive_eq(name, origin.name)) {
      return origin.num_fmt_id;
    }
  }
  return 0U;
}

bool builtin_passes_entry_format(std::string_view name) {
  static constexpr std::string_view kPassing[] = {"AVERAGE", "INT", "MAX", "MIN", "ROUND", "SUM"};
  for (const std::string_view passing : kPassing) {
    if (strings::case_insensitive_eq(name, passing)) {
      return true;
    }
  }
  return false;
}

const AstNode* find_uncallable_builtin_callee(const AstNode& root) {
  if (root.kind() == NodeKind::LambdaCall) {
    const AstNode& callee = root.as_lambda_call_callee();
    if (callee.kind() == NodeKind::Call) {
      const std::string name = parser::strip_storage_prefixes(callee.as_call_name());
      if (resolve_builtin_function_name(name) != nullptr && !builtin_returns_reference(name)) {
        return &callee;
      }
    }
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_uncallable_builtin_callee(child);
    return hit != nullptr;
  });
  return hit;
}

const AstNode* find_overlong_external_sheet(const AstNode& root) {
  const auto overlong = [](std::string_view sheet) { return utf16_units_in(sheet) > sheet_names::kMaxNameUnits; };
  if (root.kind() == NodeKind::ExternalRef &&
      (overlong(root.as_external_ref_sheet()) || overlong(root.as_external_ref_sheet_end()))) {
    return &root;
  }
  if (const parser::RefErrorSite* site = root.kind() == NodeKind::ErrorLiteral ? root.as_ref_error_site() : nullptr;
      site != nullptr && site->form == parser::RefErrorSite::Form::kExternal &&
      (overlong(site->sheet) || overlong(site->sheet_end))) {
    return &root;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_overlong_external_sheet(child);
    return hit != nullptr;
  });
  return hit;
}

const AstNode* find_reference_to_sheet(const AstNode& root, bool (*refused)(const void* ctx, std::string_view sheet),
                                       const void* ctx) {
  const parser::Reference* ref = nullptr;
  if (root.kind() == NodeKind::Ref) {
    ref = &root.as_ref();
  } else if (root.kind() == NodeKind::SpillRef && root.as_spill_ref_anchor_expr() == nullptr) {
    ref = &root.as_spill_ref();
  }
  if (ref != nullptr && !ref->sheet.empty() && refused(ctx, ref->sheet)) {
    return &root;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_reference_to_sheet(child, refused, ctx);
    return hit != nullptr;
  });
  return hit;
}

const AstNode* find_anchor_array_call(const AstNode& root) {
  if (root.kind() == NodeKind::Call &&
      strings::case_insensitive_eq(parser::strip_storage_prefixes(root.as_call_name()), parser::kAnchorArrayFn)) {
    return &root;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_anchor_array_call(child);
    return hit != nullptr;
  });
  return hit;
}

namespace {

// A call refused as an Excel 4.0 macro call, unless `name` is a LET name in
// `bound`: Excel lets a LET name shadow a command, but not a LAMBDA parameter.
// The dialog form, one trailing `?` (`ABS?(1)`, `OPEN?()`), is refused for every
// built-in and every Ftab row, and for a Cetab row only when it is macro-only.
bool refused_command_callee(std::string_view callee, const std::vector<std::string_view>& bound) {
  const std::string name = parser::strip_storage_prefixes(callee);
  for (const std::string_view b : bound) {
    if (strings::case_insensitive_eq(b, name)) {
      return false;
    }
  }
  if (name.size() > 1 && name.back() == '?') {
    const std::string_view stem(name.data(), name.size() - 1);
    if (resolve_builtin_function_name(stem) != nullptr) {
      return true;
    }
    const parser::XlsbFuncEntry* row = parser::lookup_command_by_name(stem);
    return row != nullptr && (row->kind == parser::FuncTab::kFtab || row->macro_only);
  }
  if (resolve_builtin_function_name(name) != nullptr) {
    return false;
  }
  const parser::XlsbFuncEntry* row = parser::lookup_command_by_name(name);
  return row != nullptr && row->macro_only;
}

const AstNode* find_refused_command_call_in(const AstNode& root, std::vector<std::string_view>& bound) {
  if (root.kind() == NodeKind::Call && refused_command_callee(root.as_call_name(), bound)) {
    return &root;
  }
  if (root.kind() == NodeKind::LambdaCall) {
    // A sheet- or book-qualified callee (`Sheet1!Goto(1)`, `[0]!Open(1)`) is never a LET name.
    const AstNode& callee = root.as_lambda_call_callee();
    const std::vector<std::string_view> none;
    if ((callee.kind() == NodeKind::NameRef && !callee.as_name_sheet().empty() &&
         refused_command_callee(callee.as_name(), none)) ||
        (parser::is_self_book_name_ref(callee) && refused_command_callee(callee.as_external_ref_name(), none))) {
      return &root;
    }
  }
  if (root.kind() == NodeKind::LetBinding) {
    const std::size_t depth = bound.size();
    const AstNode* hit = nullptr;
    for (std::uint32_t i = 0; hit == nullptr && i < root.as_let_binding_count(); ++i) {
      hit = find_refused_command_call_in(root.as_let_binding_expr(i), bound);
      bound.push_back(root.as_let_binding_name(i));
    }
    if (hit == nullptr) {
      hit = find_refused_command_call_in(root.as_let_body(), bound);
    }
    bound.resize(depth);
    return hit;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_refused_command_call_in(child, bound);
    return hit != nullptr;
  });
  return hit;
}

}  // namespace

const AstNode* find_refused_command_call(const AstNode& root) {
  std::vector<std::string_view> bound;
  return find_refused_command_call_in(root, bound);
}

namespace {

struct R1C1NameScan {
  char row;
  char col;
  std::vector<std::string_view> bound;
};

// A sheet- or book-qualified name is never a LET or LAMBDA name, so only an
// unqualified one (`qualified` false) can be bound.
bool refused_r1c1_name(std::string_view name, bool qualified, const R1C1NameScan& scan) {
  for (const std::string_view b : scan.bound) {
    if (!qualified && sheet_names::wide_equal(b, name)) {
      return false;
    }
  }
  // A whole invariant R1C1 reference is what the A1 entry fallback reads, in every locale.
  if (opens_with_r1c1(name, 'R', 'C') && !opens_with_r1c1_run(name, 'R', 'C')) {
    return false;
  }
  return opens_with_r1c1_run(name, scan.row, scan.col);
}

const AstNode* find_refused_r1c1_name_in(const AstNode& root, R1C1NameScan& scan) {
  const std::size_t depth = scan.bound.size();
  if (root.kind() == NodeKind::LetBinding) {
    const AstNode* hit = nullptr;
    for (std::uint32_t i = 0; hit == nullptr && i < root.as_let_binding_count(); ++i) {
      hit = find_refused_r1c1_name_in(root.as_let_binding_expr(i), scan);
      scan.bound.push_back(root.as_let_binding_name(i));
    }
    if (hit == nullptr) {
      hit = find_refused_r1c1_name_in(root.as_let_body(), scan);
    }
    scan.bound.resize(depth);
    return hit;
  }
  if (root.kind() == NodeKind::Lambda) {
    for (std::uint32_t i = 0; i < root.as_lambda_param_count(); ++i) {
      scan.bound.push_back(root.as_lambda_param(i));
    }
    const AstNode* hit = find_refused_r1c1_name_in(root.as_lambda_body(), scan);
    scan.bound.resize(depth);
    return hit;
  }
  if ((root.kind() == NodeKind::NameRef && refused_r1c1_name(root.as_name(), !root.as_name_sheet().empty(), scan)) ||
      (root.kind() == NodeKind::Call && refused_r1c1_name(root.as_call_name(), false, scan)) ||
      (parser::is_self_book_name_ref(root) && refused_r1c1_name(root.as_external_ref_name(), true, scan))) {
    return &root;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_refused_r1c1_name_in(child, scan);
    return hit != nullptr;
  });
  return hit;
}

}  // namespace

const AstNode* find_refused_r1c1_name(const AstNode& root, char row_letter, char col_letter) {
  R1C1NameScan scan{row_letter, col_letter, {}};
  return find_refused_r1c1_name_in(root, scan);
}

const AstNode* find_refused_table_reference(const AstNode& root, char row_letter, char col_letter,
                                            bool (*is_table)(const void* ctx, std::string_view name), const void* ctx) {
  if (root.kind() == NodeKind::StructuredRef &&
      opens_with_r1c1(root.as_structured_ref_table(), row_letter, col_letter) &&
      is_table(ctx, root.as_structured_ref_table())) {
    return &root;
  }
  const AstNode* hit = nullptr;
  parser::any_child_node(root, [&](const AstNode& child) {
    hit = find_refused_table_reference(child, row_letter, col_letter, is_table, ctx);
    return hit != nullptr;
  });
  return hit;
}

namespace {

AstNode* parse_entry(std::string_view src, Arena& arena, parser::ParserOptions opts) {
  AstNode* root = parser::parse_strict(src, arena, opts);
  if (root == nullptr || find_qualified_builtin_call_in(*root, &builtin_on_every_host) != nullptr) {
    return nullptr;
  }
  return root;
}

AstNode* parse_entry_reporting(std::string_view src, Arena& arena, parser::ParseFailure* out,
                               parser::ParserOptions opts) {
  AstNode* root = parser::parse_entry_with_diagnostics(src, arena, out, opts);
  if (root == nullptr) {
    return nullptr;
  }
  if (const AstNode* callee = find_qualified_builtin_call_in(*root, &builtin_on_every_host); callee != nullptr) {
    out->code = parser::ParseErrorCode::EntryQualifiedBuiltin;
    out->range = callee->range();
    out->message = parser::default_message(out->code);
    return nullptr;
  }
  return root;
}

}  // namespace

AstNode* parse_formula_entry(std::string_view src, Arena& arena) {
  return parse_entry(src, arena, parser::ParserOptions{});
}

AstNode* parse_formula_entry_with_diagnostics(std::string_view src, Arena& arena, parser::ParseFailure* out) {
  return parse_entry_reporting(src, arena, out, parser::ParserOptions{});
}

AstNode* parse_name_body(std::string_view src, Arena& arena) {
  return parse_entry(src, arena, parser::name_body_options());
}

AstNode* parse_name_body_with_diagnostics(std::string_view src, Arena& arena, parser::ParseFailure* out) {
  return parse_entry_reporting(src, arena, out, parser::name_body_options());
}

}  // namespace eval
}  // namespace formulon
