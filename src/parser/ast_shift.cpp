//
// Generic reference-transform walker over the parser AST.
//
// The walker rebuilds nodes only on the path that actually changes:
// identity walks return the original pointer. This keeps the relative-
// shift fast path (used per CF rule, per candidate cell) allocation-free
// when no reference is rewritten.

#include "parser/ast_shift.h"

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "parser/parser_detail.h"
#include "parser/ref_transforms.h"
#include "parser/reference.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {

// ---------------------------------------------------------------------------
// RefTransform default hooks
// ---------------------------------------------------------------------------

std::optional<std::pair<Reference, Reference>> RefTransform::apply_range(const Reference& lhs,
                                                                         const Reference& rhs) const {
  const std::optional<Reference> rewritten_lhs = apply(lhs);
  if (!rewritten_lhs.has_value()) {
    return std::nullopt;
  }
  const std::optional<Reference> rewritten_rhs = apply(rhs);
  if (!rewritten_rhs.has_value()) {
    return std::nullopt;
  }
  return std::make_pair(*rewritten_lhs, *rewritten_rhs);
}

std::optional<RefTransform::Ref3DSheetSpan> RefTransform::apply_ref3d_span(std::string_view begin,
                                                                           std::string_view end) const {
  return Ref3DSheetSpan{begin, end};
}

std::optional<std::string_view> RefTransform::apply_name_sheet(std::string_view sheet) const {
  return sheet;
}

std::optional<StructuredRefTarget> RefTransform::apply_structured_ref(std::string_view table,
                                                                      std::string_view /*column*/) const {
  return StructuredRefTarget{table, {}};
}

std::optional<RefTransform::NameRespell> RefTransform::apply_name(std::string_view /*sheet*/,
                                                                  std::string_view /*name*/) const {
  return std::nullopt;
}

std::optional<std::string_view> RefTransform::apply_call_name(std::string_view /*name*/) const {
  return std::nullopt;
}

bool RefTransform::is_bound(std::string_view name) const {
  for (const std::string_view bound : bound_names_) {
    if (strings::case_insensitive_eq(bound, name)) {
      return true;
    }
  }
  return false;
}

const AstNode* RefTransform::apply_external_ref(const AstNode& node, Arena& /*arena*/) const {
  return &node;
}

const AstNode* RefTransform::apply_ref_error_site(const AstNode& node, const RefErrorSite& /*site*/,
                                                  Arena& /*arena*/) const {
  return &node;
}

namespace {

// Builds a `#REF!` error literal node. Returns nullptr on arena failure.
AstNode* MakeRefError(Arena& arena) {
  return make_error_literal(arena, ErrorCode::Ref);
}

// The `#REF!` that `first` (or the area `first:last`) collapses to under
// `transform`: kept qualifier only when one was written, or the kept address.
AstNode* CollapseRef(Arena& arena, const RefTransform& transform, const Reference& first, const Reference* last) {
  switch (transform.collapse_form()) {
    case RefCollapse::kKeepSheet:
      if (!first.sheet.empty()) {
        return make_qualified_ref_error(arena, first.sheet, first.sheet_quoted);
      }
      break;
    case RefCollapse::kKeepAddress:
      return make_dead_sheet_ref_error(arena, &first, last);
    case RefCollapse::kBare:
      break;
  }
  return MakeRefError(arena);
}

// Forward declaration: the recursive worker. Returns the rewritten node;
// when nothing changed it returns `&node` directly so the caller can skip
// allocation.
const AstNode* TransformNode(const AstNode& node, Arena& arena, const RefTransform& transform);

// Transforms a child list once, allocating scratch only after the first
// changed child. At that point the untouched prefix is copied from the
// original node and each later transformed child is appended exactly once.
// This keeps identity walks allocation-free without losing preceding siblings
// when a change appears in the middle of a variadic node.
bool TransformChildList(const AstNode& node, std::uint32_t first, std::uint32_t count, Arena& arena,
                        const RefTransform& transform, std::vector<const AstNode*>* out, bool* changed) {
  if (*changed) {
    out->reserve(count);
  }
  for (std::uint32_t i = 0; i < count; ++i) {
    const AstNode& child = detail::ast_child_at(node, first + i);
    const AstNode* updated = TransformNode(child, arena, transform);
    if (updated == nullptr) {
      return false;
    }
    if (!*changed) {
      if (updated == &child) {
        continue;
      }
      *changed = true;
      out->reserve(count);
      for (std::uint32_t prefix = 0; prefix < i; ++prefix) {
        out->push_back(&detail::ast_child_at(node, first + prefix));
      }
    }
    out->push_back(updated);
  }
  return true;
}

bool SameReference(const Reference& lhs, const Reference& rhs) {
  return lhs.sheet.data() == rhs.sheet.data() && lhs.sheet.size() == rhs.sheet.size() &&
         lhs.sheet_quoted == rhs.sheet_quoted && lhs.col == rhs.col && lhs.row == rhs.row &&
         lhs.col_abs == rhs.col_abs && lhs.row_abs == rhs.row_abs && lhs.is_full_col == rhs.is_full_col &&
         lhs.is_full_row == rhs.is_full_row;
}

const AstNode* TransformRef(const AstNode& node, Arena& arena, const RefTransform& transform) {
  std::optional<Reference> rewritten = transform.apply(node.as_ref());
  if (!rewritten.has_value()) {
    return CollapseRef(arena, transform, node.as_ref(), nullptr);
  }
  // Identity short-circuit: avoid an allocation when the transform was a
  // no-op for this reference.
  const Reference& orig = node.as_ref();
  const Reference& nr = *rewritten;
  if (SameReference(orig, nr)) {
    return &node;
  }
  return make_ref(arena, nr);
}

const AstNode* TransformSpillRef(const AstNode& node, Arena& arena, const RefTransform& transform) {
  if (const AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
    // A computed anchor carries its references inside the sub-expression,
    // so the rewrite belongs there; the operator itself has nothing to
    // shift.
    const AstNode* moved = TransformNode(*anchor, arena, transform);
    if (moved == nullptr) {
      return nullptr;
    }
    return moved == anchor ? &node : make_spill_ref_expr(arena, moved);
  }
  std::optional<Reference> rewritten = transform.apply(node.as_spill_ref());
  if (!rewritten.has_value()) {
    // The `#` survives the collapse: `D5#` becomes `#REF!#`.
    const AstNode* collapsed = CollapseRef(arena, transform, node.as_spill_ref(), nullptr);
    return collapsed == nullptr ? nullptr : make_spill_ref_expr(arena, collapsed);
  }
  const Reference& orig = node.as_spill_ref();
  const Reference& nr = *rewritten;
  if (SameReference(orig, nr)) {
    return &node;
  }
  return make_spill_ref(arena, nr);
}

// The node the parser builds for `sheet!first` or `sheet!first:last`: a
// qualified Ref, or a `:` pair whose bare second corner shares the qualifier.
const AstNode* MakeSingleSheetRef(Arena& arena, std::string_view sheet, const Reference& first, const Reference* last) {
  Reference lhs = first;
  lhs.sheet = sheet;
  lhs.sheet_quoted = local_sheet_needs_quoting_a1(sheet);
  AstNode* lhs_node = make_ref(arena, lhs);
  if (lhs_node == nullptr || last == nullptr) {
    return lhs_node;
  }
  AstNode* rhs_node = make_ref(arena, without_sheet(*last));
  if (rhs_node == nullptr) {
    return nullptr;
  }
  return make_range_op(arena, lhs_node, rhs_node, /*spliced=*/lhs.is_full_col || lhs.is_full_row);
}

const AstNode* TransformRef3D(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const Reference& first = node.as_ref3d_cell();
  const bool is_range = node.as_ref3d_is_range();
  const Reference& last = node.as_ref3d_cell_end();
  std::optional<Reference> rewritten_first;
  std::optional<Reference> rewritten_last;
  if (transform.preserves_ref3d_coordinates()) {
    // A 3-D reference applies one coordinate rectangle across a sheet span.
    // Excel leaves that shared tail unchanged for row/column structural
    // edits, even when the edited sheet is inside the span or owns the
    // formula. The transform can still rename the span endpoints below.
    rewritten_first = first;
    rewritten_last = last;
  } else if (is_range) {
    // A 3-D range tail is one rectangle even though its sheet span lives
    // outside the two Reference values. Give structural transforms the same
    // pair-level hook used by ordinary RangeOp nodes so deleting one tail
    // endpoint shrinks the surviving interval instead of poisoning it.
    const std::optional<std::pair<Reference, Reference>> rewritten_range = transform.apply_range(first, last);
    if (!rewritten_range.has_value()) {
      return MakeRefError(arena);
    }
    rewritten_first = rewritten_range->first;
    rewritten_last = rewritten_range->second;
  } else {
    rewritten_first = transform.apply(first);
    if (!rewritten_first.has_value()) {
      return MakeRefError(arena);
    }
    rewritten_last = last;
  }

  // Ref3D stores its workbook-local sheet span outside Reference, so the
  // span endpoints route through their own hook rather than through `apply`.
  const std::string_view begin = node.as_ref3d_sheet_begin();
  const std::string_view end = node.as_ref3d_sheet_end();
  const std::optional<RefTransform::Ref3DSheetSpan> rewritten_span = transform.apply_ref3d_span(begin, end);
  if (!rewritten_span.has_value()) {
    if (transform.collapse_form() == RefCollapse::kKeepAddress) {
      return make_dead_sheet_ref_error(arena, &*rewritten_first, is_range ? &*rewritten_last : nullptr);
    }
    return MakeRefError(arena);
  }
  const std::string_view final_begin = rewritten_span->begin;
  const std::string_view final_end = rewritten_span->end;
  if (rewritten_span->collapse) {
    return MakeSingleSheetRef(arena, final_begin, *rewritten_first, is_range ? &*rewritten_last : nullptr);
  }
  if (final_begin == begin && final_end == end && SameReference(first, *rewritten_first) &&
      (!is_range || SameReference(last, *rewritten_last))) {
    return &node;
  }
  if (is_range) {
    return make_ref3d_range(arena, final_begin, final_end, *rewritten_first, *rewritten_last);
  }
  return make_ref3d(arena, final_begin, final_end, *rewritten_first);
}

const AstNode* TransformStructuredRef(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::string_view table = node.as_structured_ref_table();
  const std::string_view column = node.as_structured_ref_column();
  const std::optional<StructuredRefTarget> mapped = transform.apply_structured_ref(table, column);
  if (!mapped.has_value()) {
    return MakeRefError(arena);
  }
  const std::string_view new_column = mapped->column.empty() ? column : std::string_view(mapped->column);
  if (mapped->table == table && new_column == column) {
    return &node;
  }
  return make_structured_ref(arena, mapped->table, new_column, node.as_structured_ref_modifier());
}

const AstNode* TransformNameRef(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::string_view sheet = node.as_name_sheet();
  if (!sheet.empty() || !transform.is_bound(node.as_name())) {
    if (const std::optional<RefTransform::NameRespell> respelled = transform.apply_name(sheet, node.as_name())) {
      if (respelled->to_book) {
        return make_external_name_ref(arena, "", detail::kSelfBookIndex, "", respelled->name);
      }
      return sheet.empty() ? make_name_ref(arena, respelled->name)
                           : make_sheet_name_ref(arena, sheet, respelled->name, node.as_name_sheet_quoted());
    }
  }
  if (sheet.empty()) {
    return &node;
  }
  const std::optional<std::string_view> mapped = transform.apply_name_sheet(sheet);
  if (!mapped.has_value()) {
    if (transform.rebinds_name_to_book(sheet, node.as_name())) {
      return make_external_name_ref(arena, "", detail::kSelfBookIndex, "", node.as_name());
    }
    return MakeRefError(arena);
  }
  if (*mapped == sheet) {
    return &node;
  }
  return make_sheet_name_ref(arena, *mapped, node.as_name(), local_sheet_needs_quoting_a1(*mapped));
}

const AstNode* TransformUnary(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const AstNode* operand = TransformNode(node.as_unary_operand(), arena, transform);
  if (operand == nullptr) {
    return nullptr;
  }
  if (operand == &node.as_unary_operand()) {
    return &node;
  }
  return make_unary_op(arena, node.as_unary_op(), const_cast<AstNode*>(operand));
}

const AstNode* TransformBinary(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t n = node.as_binary_arity();
  std::vector<const AstNode*> operands;
  bool changed = false;
  if (!TransformChildList(node, 0, n, arena, transform, &operands, &changed)) {
    return nullptr;
  }
  if (!changed) {
    return &node;
  }
  return make_chain_with_operands(arena, node, operands.data());
}

// A `Sheet!#REF!` follows its sheet through `apply_name_sheet`; a dead-sheet
// `#REF!A1` is never moved, not even by a relative shift.
const AstNode* TransformErrorLiteral(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const RefErrorSite* site = node.as_ref_error_site();
  if (site == nullptr || site->form == RefErrorSite::Form::kDeadSheet) {
    return &node;
  }
  if (const AstNode* rewritten = transform.apply_ref_error_site(node, *site, arena); rewritten != &node) {
    return rewritten;
  }
  if (site->form != RefErrorSite::Form::kQualified) {
    return &node;
  }
  const std::optional<std::string_view> mapped = transform.apply_name_sheet(site->sheet);
  if (!mapped.has_value()) {
    return transform.collapse_form() == RefCollapse::kKeepAddress ? make_dead_sheet_ref_error(arena, nullptr, nullptr)
                                                                  : MakeRefError(arena);
  }
  if (*mapped == site->sheet) {
    return &node;
  }
  return make_qualified_ref_error(arena, *mapped, local_sheet_needs_quoting_a1(*mapped));
}

// True for any `#REF!`, sited or not.
bool IsRefError(const AstNode& node) {
  return node.kind() == NodeKind::ErrorLiteral && node.as_error_literal() == ErrorCode::Ref;
}

// The qualifier a bare reference operand of `range` evaluates under: the
// first sheet a written-out reference operand names. `Sheet2!A1:C3:E5` reads
// E5 on Sheet2 too, so a transform keyed on `ref.sheet` must see it there.
const Reference* ChainSheetOwner(const AstNode& range) noexcept {
  for (std::uint32_t i = 0; i < range.as_range_arity(); ++i) {
    const AstNode& operand = range.as_range_operand(i);
    if (operand.kind() == NodeKind::Ref && !operand.as_ref().sheet.empty()) {
      return &operand.as_ref();
    }
  }
  return nullptr;
}

// `ref` as handed to a transform: a bare operand borrows `owner`'s qualifier.
Reference OnSheetOf(const Reference& ref, const Reference* owner) noexcept {
  Reference out = ref;
  if (owner != nullptr && ref.sheet.empty()) {
    out.sheet = owner->sheet;
    out.sheet_quoted = owner->sheet_quoted;
  }
  return out;
}

// Drops a qualifier `OnSheetOf` lent to `orig` again. Transforms map a sheet
// by its name alone, so the lent qualifier came back as the owner's image
// and the operand keeps Excel's bare spelling (`Sheet1!A1:A10`).
Reference BareAgain(const Reference& orig, Reference rewritten) noexcept {
  return orig.sheet.empty() ? without_sheet(rewritten) : rewritten;
}

// Rewrites a `:` chain token by token, as Excel tokenises it. An area token
// (`A1:A3`, `A:C`) moves as one interval through `apply_range`, so deleting
// row 1 shrinks `A1:A3` to `A1:A2` instead of poisoning it; a reference
// operand moves through `apply`; any other operand is walked as a subtree.
// Every reference operand is transformed on the sheet it evaluates on, and
// an area token whose halves land on one whole column or row becomes the
// single Ref the parser builds for that text (`A:A`, never `A:A:A:A`).
const AstNode* TransformRange(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t n = node.as_range_arity();
  const Reference* const chain_owner = ChainSheetOwner(node);
  std::vector<const AstNode*> operands;
  // Per output operand, the splice flag joining it to the previous one.
  std::vector<std::uint8_t> links;
  operands.reserve(n);
  links.reserve(n);
  bool changed = false;
  for (std::uint32_t i = 0; i < n;) {
    const std::uint32_t width = range_token_width(node, i);
    const AstNode& lhs_node = node.as_range_operand(i);
    i += width;
    if (lhs_node.kind() != NodeKind::Ref) {
      const AstNode* updated = TransformNode(lhs_node, arena, transform);
      if (updated == nullptr) {
        return nullptr;
      }
      // An endpoint that collapsed to `#REF!` poisons the whole range
      // expression -- this matches Excel's behaviour for `#REF!:#REF!` shapes.
      if (IsRefError(*updated)) {
        return MakeRefError(arena);
      }
      operands.push_back(updated);
      links.push_back(0U);
      changed = changed || updated != &lhs_node;
      continue;
    }
    const Reference& lhs_orig = lhs_node.as_ref();
    if (width == 1U) {
      const std::optional<Reference> rewritten = transform.apply(OnSheetOf(lhs_orig, chain_owner));
      if (!rewritten.has_value()) {
        return MakeRefError(arena);
      }
      const Reference out = BareAgain(lhs_orig, *rewritten);
      links.push_back(0U);
      if (SameReference(lhs_orig, out)) {
        operands.push_back(&lhs_node);
        continue;
      }
      AstNode* ref = make_ref(arena, out);
      if (ref == nullptr) {
        return nullptr;
      }
      ref->set_paren_depth(lhs_node.paren_depth());
      operands.push_back(ref);
      changed = true;
      continue;
    }
    // The second corner of an area token is always written bare and shares
    // the first corner's qualifier, or the chain's when the first is bare.
    const AstNode& rhs_node = node.as_range_operand(i - 1U);
    const Reference& rhs_orig = rhs_node.as_ref();
    const Reference* const token_owner = lhs_orig.sheet.empty() ? chain_owner : &lhs_orig;
    const std::optional<std::pair<Reference, Reference>> rewritten =
        transform.apply_range(OnSheetOf(lhs_orig, chain_owner), OnSheetOf(rhs_orig, token_owner));
    if (!rewritten.has_value()) {
      // The token's written corners, never the qualifier `OnSheetOf` lent.
      return CollapseRef(arena, transform, lhs_orig, &rhs_orig);
    }
    const Reference lhs_out = BareAgain(lhs_orig, rewritten->first);
    const Reference rhs_out = BareAgain(rhs_orig, rewritten->second);
    const bool spliced = node.as_range_spliced(i - 2U);
    if (SameReference(lhs_orig, lhs_out) && SameReference(rhs_orig, rhs_out)) {
      operands.push_back(&lhs_node);
      operands.push_back(&rhs_node);
      links.push_back(0U);
      links.push_back(spliced ? 1U : 0U);
      continue;
    }
    changed = true;
    AstNode* lhs = make_ref(arena, lhs_out);
    if (lhs == nullptr) {
      return nullptr;
    }
    operands.push_back(lhs);
    links.push_back(0U);
    if (spliced && whole_axis_pair_is_single(lhs_out, rhs_out)) {
      continue;
    }
    AstNode* rhs = make_ref(arena, rhs_out);
    if (rhs == nullptr) {
      return nullptr;
    }
    operands.push_back(rhs);
    links.push_back(spliced ? 1U : 0U);
  }
  if (!changed) {
    return &node;
  }
  if (operands.size() == 1U) {
    return operands.front();
  }
  return make_range_chain(arena, operands.data(), links.data() + 1, static_cast<std::uint32_t>(operands.size()));
}

const AstNode* TransformIntersect(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const AstNode* lhs = TransformNode(node.as_intersect_lhs(), arena, transform);
  if (lhs == nullptr) {
    return nullptr;
  }
  const AstNode* rhs = TransformNode(node.as_intersect_rhs(), arena, transform);
  if (rhs == nullptr) {
    return nullptr;
  }
  if (lhs == &node.as_intersect_lhs() && rhs == &node.as_intersect_rhs()) {
    return &node;
  }
  return make_intersect_op(arena, const_cast<AstNode*>(lhs), const_cast<AstNode*>(rhs));
}

const AstNode* TransformImplicitIntersection(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const AstNode* operand = TransformNode(node.as_implicit_intersection_operand(), arena, transform);
  if (operand == nullptr) {
    return nullptr;
  }
  if (operand == &node.as_implicit_intersection_operand()) {
    return &node;
  }
  return make_implicit_intersection(arena, const_cast<AstNode*>(operand));
}

const AstNode* TransformUnion(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t n = node.as_union_arity();
  std::vector<const AstNode*> kids;
  bool changed = false;
  if (!TransformChildList(node, 0, n, arena, transform, &kids, &changed)) {
    return nullptr;
  }
  if (!changed) {
    return &node;
  }
  return make_union_op(arena, kids.data(), n);
}

const AstNode* TransformCall(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t n = node.as_call_arity();
  std::vector<const AstNode*> args;
  bool changed = false;
  if (!TransformChildList(node, 0, n, arena, transform, &args, &changed)) {
    return nullptr;
  }
  std::string_view name = node.as_call_name();
  if (!transform.is_bound(name)) {
    if (const std::optional<std::string_view> respelled = transform.apply_call_name(name)) {
      name = *respelled;
      if (!changed) {
        changed = true;
        for (std::uint32_t i = 0; i < n; ++i) {
          args.push_back(&detail::ast_child_at(node, i));
        }
      }
    }
  }
  if (!changed) {
    return &node;
  }
  return make_call(arena, name, n == 0 ? nullptr : args.data(), n);
}

const AstNode* TransformArrayLiteral(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t rows = node.as_array_rows();
  const std::uint32_t cols = node.as_array_cols();
  const std::uint32_t total = rows * cols;
  std::vector<const AstNode*> elems;
  bool changed = false;
  if (!TransformChildList(node, 0, total, arena, transform, &elems, &changed)) {
    return nullptr;
  }
  if (!changed) {
    return &node;
  }
  return make_array_literal(arena, rows, cols, elems.data());
}

const AstNode* TransformLambda(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t bound = node.as_lambda_param_count();
  for (std::uint32_t i = 0; i < bound; ++i) {
    transform.bind_name(node.as_lambda_param(i));
  }
  const AstNode* body = TransformNode(node.as_lambda_body(), arena, transform);
  transform.unbind_names(bound);
  if (body == nullptr) {
    return nullptr;
  }
  if (body == &node.as_lambda_body()) {
    return &node;
  }
  // Re-collect parameter names from the original; the lambda factory copies
  // them into the destination arena.
  const std::uint32_t pn = node.as_lambda_param_count();
  std::vector<std::string_view> params;
  params.reserve(pn);
  for (std::uint32_t i = 0; i < pn; ++i) {
    params.push_back(node.as_lambda_param(i));
  }
  return make_lambda(arena, pn == 0 ? nullptr : params.data(), pn, node.as_lambda_optional_count(),
                     const_cast<AstNode*>(body));
}

const AstNode* TransformLet(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const std::uint32_t n = node.as_let_binding_count();
  std::vector<const AstNode*> exprs;
  bool changed = false;
  // Each binding sees the names bound before it; the body sees them all.
  std::uint32_t bound = 0;
  const AstNode* body = nullptr;
  for (; bound < n; ++bound) {
    const AstNode& expr = node.as_let_binding_expr(bound);
    const AstNode* updated = TransformNode(expr, arena, transform);
    if (updated == nullptr) {
      break;
    }
    if (!changed && updated != &expr) {
      changed = true;
      for (std::uint32_t prefix = 0; prefix < bound; ++prefix) {
        exprs.push_back(&node.as_let_binding_expr(prefix));
      }
    }
    if (changed) {
      exprs.push_back(updated);
    }
    transform.bind_name(node.as_let_binding_name(bound));
  }
  if (bound == n) {
    body = TransformNode(node.as_let_body(), arena, transform);
  }
  transform.unbind_names(bound);
  if (body == nullptr) {
    return nullptr;
  }
  if (!changed && body == &node.as_let_body()) {
    return &node;
  }
  std::vector<std::string_view> names;
  names.reserve(n);
  for (std::uint32_t i = 0; i < n; ++i) {
    names.push_back(node.as_let_binding_name(i));
  }
  if (!changed) {
    exprs.reserve(n);
    for (std::uint32_t i = 0; i < n; ++i) {
      exprs.push_back(&node.as_let_binding_expr(i));
    }
  }
  return make_let_binding(arena, names.data(), exprs.data(), n, const_cast<AstNode*>(body));
}

const AstNode* TransformLambdaCall(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const AstNode* callee = TransformNode(node.as_lambda_call_callee(), arena, transform);
  if (callee == nullptr) {
    return nullptr;
  }
  // `Sheet2!Fn(3)` whose sheet is removed collapses whole to `#REF!`: an
  // error literal is no callee `(` can follow. A rebound callee stays `[0]!Fn(3)`.
  if (node.as_lambda_call_callee().kind() == NodeKind::NameRef && callee->kind() == NodeKind::ErrorLiteral) {
    return callee;
  }
  const std::uint32_t n = node.as_lambda_call_arity();
  std::vector<const AstNode*> args;
  bool changed = (callee != &node.as_lambda_call_callee());
  if (!TransformChildList(node, 1, n, arena, transform, &args, &changed)) {
    return nullptr;
  }
  if (!changed) {
    return &node;
  }
  return make_lambda_call(arena, const_cast<AstNode*>(callee), n == 0 ? nullptr : args.data(), n);
}

const AstNode* TransformNodeBare(const AstNode& node, Arena& arena, const RefTransform& transform) {
  switch (node.kind()) {
    case NodeKind::ErrorLiteral:
      return TransformErrorLiteral(node, arena, transform);
    case NodeKind::Literal:
    case NodeKind::ErrorPlaceholder:
      return &node;
    // A cross-workbook reference addresses another file's grid. Inserting
    // or deleting rows here cannot move a cell there, and Excel leaves
    // such a reference untouched for exactly that reason; a transform that
    // does rewrite one overrides `apply_external_ref`.
    case NodeKind::ExternalRef:
      return transform.apply_external_ref(node, arena);
    case NodeKind::StructuredRef:
      return TransformStructuredRef(node, arena, transform);
    case NodeKind::Ref:
      return TransformRef(node, arena, transform);
    case NodeKind::SpillRef:
      return TransformSpillRef(node, arena, transform);
    case NodeKind::Ref3D:
      return TransformRef3D(node, arena, transform);
    case NodeKind::NameRef:
      return TransformNameRef(node, arena, transform);
    case NodeKind::UnaryOp:
      return TransformUnary(node, arena, transform);
    case NodeKind::BinaryOp:
      return TransformBinary(node, arena, transform);
    case NodeKind::RangeOp:
      return TransformRange(node, arena, transform);
    case NodeKind::UnionOp:
      return TransformUnion(node, arena, transform);
    case NodeKind::IntersectOp:
      return TransformIntersect(node, arena, transform);
    case NodeKind::ImplicitIntersection:
      return TransformImplicitIntersection(node, arena, transform);
    case NodeKind::Call:
      return TransformCall(node, arena, transform);
    case NodeKind::ArrayLiteral:
      return TransformArrayLiteral(node, arena, transform);
    case NodeKind::Lambda:
      return TransformLambda(node, arena, transform);
    case NodeKind::LetBinding:
      return TransformLet(node, arena, transform);
    case NodeKind::LambdaCall:
      return TransformLambdaCall(node, arena, transform);
  }
  return &node;
}

// A rebuilt node keeps the parentheses written around the one it replaces.
const AstNode* TransformNode(const AstNode& node, Arena& arena, const RefTransform& transform) {
  const AstNode* rebuilt = TransformNodeBare(node, arena, transform);
  if (rebuilt != nullptr && rebuilt != &node && node.paren_depth() != 0U) {
    // Every node other than `node` itself is fresh from this walk's arena.
    const_cast<AstNode*>(rebuilt)->set_paren_depth(node.paren_depth());
  }
  return rebuilt;
}

}  // namespace

const AstNode* shift_refs(const AstNode& root, Arena& arena, const RefTransform& transform) {
  if (!ast_depth_within_limit(root, kMaxFormulaAstDepth)) {
    return MakeRefError(arena);
  }
  return TransformNode(root, arena, transform);
}

namespace {

FormulaRewriteResult rewrite_text(std::string_view formula, const RefTransform& transform, ParserOptions opts) {
  FormulaRewriteResult out;
  out.text.assign(formula);
  const std::string_view body = strip_formula_prefix(formula);
  const bool had_equals = body.size() != formula.size();
  if (body.empty()) {
    return out;
  }
  Arena arena;
  const AstNode* root = parse_strict(body, arena, opts);
  if (root == nullptr) {
    out.error = true;
    return out;
  }
  const AstNode* shifted = shift_refs(*root, arena, transform);
  if (shifted == nullptr) {
    out.error = true;
    return out;
  }
  if (shifted == root) {
    return out;  // Identity walk; no change required.
  }
  std::string rewritten;
  if (had_equals) {
    rewritten.push_back('=');
  }
  rewritten.append(format_formula(*shifted));
  out.text = std::move(rewritten);
  out.changed = true;
  return out;
}

}  // namespace

FormulaRewriteResult rewrite_formula(std::string_view formula, const RefTransform& transform) {
  return rewrite_text(formula, transform, ParserOptions{});
}

FormulaRewriteResult rewrite_name_body(std::string_view body, const RefTransform& transform) {
  return rewrite_text(body, transform, name_body_options());
}

const AstNode* shift_relative_refs(const AstNode& root, Arena& arena, std::int32_t row_delta, std::int32_t col_delta) {
  return shift_refs(root, arena, CopyTransform(row_delta, col_delta));
}

}  // namespace parser
}  // namespace formulon
