// Conservative AST result-shape analysis used by partial recalculation.

#include "eval/spill_potential.h"

#include <algorithm>
#include <cstdint>
#include <string_view>
#include <vector>

#include "eval/function_registry.h"
#include "eval/tree_walker_lazy_table.h"
#include "utils/strings.h"

namespace formulon::eval {
namespace {

using parser::AstNode;
using parser::NodeKind;

struct LetShape {
  std::string_view name;
  SpillPotential potential;
};

SpillPotential lookup_let_shape(std::string_view name, const std::vector<LetShape>* env) noexcept {
  if (env == nullptr) {
    return SpillPotential::kMaySpill;
  }
  for (auto it = env->rbegin(); it != env->rend(); ++it) {
    if (strings::case_insensitive_eq(name, it->name)) {
      return it->potential;
    }
  }
  return SpillPotential::kMaySpill;
}

SpillPotential spill_potential_impl(const AstNode& root, const FunctionRegistry* registry,
                                    std::vector<LetShape>* let_env) noexcept;

// Whether a call spills when its argument `i` does: a broadcast lifts over every argument, and a call that reduces or
// answers one value over the arguments it lifts. One of `lazy` and `def` describes the call.
bool lifts_over(const LazyEntry* lazy, const FunctionDef* def, std::uint32_t i, std::uint32_t arity) noexcept {
  if (lazy != nullptr) {
    return lazy->shape == LazyResultShape::kBroadcast || param_in_set(lazy->lift_params, i) ||
           param_in_set(lazy->value_lifts, i);
  }
  return def->result_shape == FunctionDef::ResultShape::kBroadcast || (def->first_arg_scalar && i == 0U) ||
         (def->last_arg_scalar && i > 0U && i + 1U == arity);
}

SpillPotential call_potential(const AstNode& call, const FunctionRegistry* registry,
                              std::vector<LetShape>* let_env) noexcept {
  const std::string_view name = call.as_call_name();
  const LazyEntry* lazy = find_lazy_entry(name);
  const FunctionDef* def = nullptr;
  if (lazy == nullptr || lazy->shape == LazyResultShape::kNotLazy) {
    // Without a registry every eager call is registry-sensitive. This is
    // the key distinction from an unknown call: the candidate index keeps
    // it, then partial recalculation resolves the actual runtime shape.
    if (registry == nullptr) {
      return SpillPotential::kNeedsRegistry;
    }
    lazy = nullptr;
    def = registry->lookup(name);
    // Unknown/custom calls are array-capable by contract. A missing
    // registry entry is still conservative because a host can supply it
    // to the partial/full evaluation call.
    if (def == nullptr || def->result_shape == FunctionDef::ResultShape::kArray ||
        def->result_shape == FunctionDef::ResultShape::kAuto) {
      return SpillPotential::kMaySpill;
    }
  } else if (lazy->shape == LazyResultShape::kArray) {
    return SpillPotential::kMaySpill;
  }
  SpillPotential result = SpillPotential::kNever;
  const std::uint32_t arity = call.as_call_arity();
  for (std::uint32_t i = 0; i < arity; ++i) {
    if (lifts_over(lazy, def, i, arity)) {
      result = std::max(result, spill_potential_impl(call.as_call_arg(i), registry, let_env));
    }
  }
  return result;
}

SpillPotential spill_potential_impl(const AstNode& root, const FunctionRegistry* registry,
                                    std::vector<LetShape>* let_env) noexcept {
  switch (root.kind()) {
    case NodeKind::Literal:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      return SpillPotential::kNever;
    case NodeKind::Ref:
      // `A:A` / `1:1` parse as a single `Ref` carrying a whole-axis flag,
      // and standing alone they spill the declared grid-axis rectangle. Only
      // a genuinely bounded single-cell reference is a non-producer.
      return (root.as_ref().is_full_col || root.as_ref().is_full_row) ? SpillPotential::kMaySpill
                                                                      : SpillPotential::kNever;
    case NodeKind::Ref3D:
      // A 3-D single-cell tail still expands to one value per sheet when
      // the endpoint span contains multiple sheets; without workbook order
      // in this syntax-only pass, retain array potential conservatively.
      return SpillPotential::kMaySpill;
    case NodeKind::ExternalRef:
      // A rectangle into another workbook spills exactly like a local one;
      // a single cell or a defined name naming one does not. The
      // name form stays conservative because the rectangle it names lives
      // in the external-link cache, which this syntax-only pass cannot
      // consult.
      return (root.as_external_ref_is_range() || !root.as_external_ref_name().empty()) ? SpillPotential::kMaySpill
                                                                                       : SpillPotential::kNever;
    case NodeKind::StructuredRef:
      // A structured `Table[@col]` is the single-row implicit-intersection
      // form and cannot spill; the other forms expand with the workbook.
      return root.as_structured_ref_modifier() == parser::StructuredRefModifier::At ? SpillPotential::kNever
                                                                                    : SpillPotential::kMaySpill;
    case NodeKind::SpillRef:
    case NodeKind::RangeOp:
    case NodeKind::UnionOp:
    case NodeKind::ArrayLiteral:
      return SpillPotential::kMaySpill;
    case NodeKind::Lambda:
    case NodeKind::LambdaCall:
      // A lambda's result shape follows the arguments and the name
      // environment it is invoked with, whatever its body looks like.
      return SpillPotential::kMaySpill;
    case NodeKind::ImplicitIntersection:
      // `@` is an explicit scalarization boundary, even when its child is an
      // intrinsic array or a range.
      return SpillPotential::kNever;
    case NodeKind::UnaryOp:
      return spill_potential_impl(root.as_unary_operand(), registry, let_env);
    case NodeKind::BinaryOp: {
      SpillPotential potential = spill_potential_impl(root.as_binary_operand(0), registry, let_env);
      for (std::uint32_t i = 1; i < root.as_binary_arity(); ++i) {
        potential = std::max(potential, spill_potential_impl(root.as_binary_operand(i), registry, let_env));
      }
      return potential;
    }
    case NodeKind::IntersectOp:
      return std::max(spill_potential_impl(root.as_intersect_lhs(), registry, let_env),
                      spill_potential_impl(root.as_intersect_rhs(), registry, let_env));
    case NodeKind::NameRef:
      return root.as_name_sheet().empty() ? lookup_let_shape(root.as_name(), let_env) : SpillPotential::kMaySpill;
    case NodeKind::LetBinding: {
      std::vector<LetShape> local_env = let_env == nullptr ? std::vector<LetShape>{} : *let_env;
      for (std::uint32_t i = 0; i < root.as_let_binding_count(); ++i) {
        const SpillPotential binding = spill_potential_impl(root.as_let_binding_expr(i), registry, &local_env);
        local_env.push_back({root.as_let_binding_name(i), binding});
      }
      return spill_potential_impl(root.as_let_body(), registry, &local_env);
    }
    case NodeKind::Call:
      return call_potential(root, registry, let_env);
  }
  return SpillPotential::kMaySpill;
}

}  // namespace

SpillPotential spill_potential(const parser::AstNode& root) noexcept {
  return spill_potential_impl(root, nullptr, nullptr);
}

SpillPotential spill_potential(const parser::AstNode& root, const FunctionRegistry& registry) noexcept {
  return spill_potential_impl(root, &registry, nullptr);
}

bool may_produce_spill(const parser::AstNode& root) noexcept {
  return spill_potential(root, default_registry()) != SpillPotential::kNever;
}

bool may_produce_spill(const parser::AstNode& root, const FunctionRegistry& registry) noexcept {
  return spill_potential(root, registry) != SpillPotential::kNever;
}

}  // namespace formulon::eval
