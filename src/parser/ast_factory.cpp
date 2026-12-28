//
// AST node factories. Storage policy: every pointer array and every string
// view stored in the AST lives in the arena passed to the factory, so the
// caller's source buffers and argv arrays may be released or mutated after the
// call returns.

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string_view>

#include "parser/ast.h"
#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "utils/arena.h"
#include "utils/expected.h"  // FM_CHECK
#include "value.h"

namespace formulon {
namespace parser {
namespace {

// Arena::intern() uses an empty view for both a legitimate empty source and
// allocation failure. Keep those cases distinct at every AST string boundary.
bool InternChecked(Arena& arena, std::string_view source, std::string_view* destination) {
  *destination = arena.intern(source);
  return source.empty() || !destination->empty();
}

// A fresh external-ref payload holding the interned qualifier; null on failure.
template <typename Payload>
Payload* NewExternalPayload(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet) {
  auto* payload = arena.create<Payload>();
  if (payload == nullptr || !InternChecked(arena, path, &payload->path) ||
      !InternChecked(arena, book, &payload->book) || !InternChecked(arena, sheet, &payload->sheet)) {
    return nullptr;
  }
  return payload;
}

// Copies an array of N const AstNode pointers into arena-owned storage.
// Returns nullptr on allocation failure or when n == 0 (callers handle the
// empty case explicitly).
const AstNode* const* CopyChildArray(Arena& arena, const AstNode* const* src, std::uint32_t n) {
  if (n == 0) {
    return nullptr;
  }
  auto* dst = arena.create_array<const AstNode*>(n);
  if (dst == nullptr) {
    return nullptr;
  }
  std::memcpy(dst, src, sizeof(const AstNode*) * n);
  return dst;
}

// Copies an array of N string_view payloads into arena-owned storage. Each
// string is itself re-interned so the AST owns both the pointer array and
// the byte storage. Returns nullptr on allocation failure or when n == 0.
const std::string_view* CopyNameArray(Arena& arena, const std::string_view* src, std::uint32_t n) {
  if (n == 0) {
    return nullptr;
  }
  auto* dst = arena.create_array<std::string_view>(n);
  if (dst == nullptr) {
    return nullptr;
  }
  for (std::uint32_t i = 0; i < n; ++i) {
    if (!InternChecked(arena, src[i], &dst[i])) {
      return nullptr;
    }
  }
  return dst;
}

}  // namespace

// ---------------------------------------------------------------------------
// Factories
// ---------------------------------------------------------------------------

AstNode* AstNode::make_node(Arena& arena, NodeKind kind) {
  AstNode* n = arena.create<AstNode>();
  if (n != nullptr) {
    n->kind_ = kind;
  }
  return n;
}

AstNode* make_literal(Arena& arena, Value v) {
  AstNode* n = AstNode::make_node(arena, NodeKind::Literal);
  if (n == nullptr) {
    return nullptr;
  }
  // Re-intern Text payloads so the AST owns the byte storage independently of
  // the caller's source (e.g. a Tokenizer arena scoped to Parser::parse()).
  // This matches the pattern used by every other factory below
  // (make_ref, make_call, make_name_ref, etc.).
  const bool text_payload = v.is_text();
  const std::string_view source_text = text_payload ? v.as_text() : std::string_view{};
  v = adopt_text_into(arena, v);
  if (text_payload && !source_text.empty() && v.as_text().empty()) {
    return nullptr;
  }
  n->data_.literal = v;
  return n;
}

AstNode* make_ref(Arena& arena, const Reference& r) {
  AstNode* n = AstNode::make_node(arena, NodeKind::Ref);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.ref = r;
  if (!InternChecked(arena, r.sheet, &n->data_.ref.sheet)) {
    return nullptr;
  }
  return n;
}

AstNode* make_spill_ref(Arena& arena, const Reference& r) {
  AstNode* n = AstNode::make_node(arena, NodeKind::SpillRef);
  if (n == nullptr) {
    return nullptr;
  }
  // The anchor reference is structurally a single cell — `is_full_col` /
  // `is_full_row` are rejected at parse time before this factory runs.
  n->data_.spill_ref.anchor = r;
  if (!InternChecked(arena, r.sheet, &n->data_.spill_ref.anchor.sheet)) {
    return nullptr;
  }
  n->data_.spill_ref.anchor_expr = nullptr;
  return n;
}

AstNode* make_spill_ref_expr(Arena& arena, const AstNode* anchor_expr) {
  AstNode* n = AstNode::make_node(arena, NodeKind::SpillRef);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.spill_ref.anchor = Reference{};
  n->data_.spill_ref.anchor_expr = anchor_expr;
  return n;
}

AstNode* AstNode::make_ref3d_node(Arena& arena, std::string_view sheet_begin, std::string_view sheet_end,
                                  const Reference& cell, const Reference& cell_end, bool is_range) {
  // Heap-allocate the payload so the AstNode union stays within its size
  // budget (see the size budget asserted in ast.h).
  auto* payload = arena.create<Ref3DPayload>();
  if (payload == nullptr) {
    return nullptr;
  }
  if (!InternChecked(arena, sheet_begin, &payload->sheet_begin) ||
      !InternChecked(arena, sheet_end, &payload->sheet_end)) {
    return nullptr;
  }
  // The span endpoints carry the sheet identity; the inner cell refs are
  // always sheet-less.
  payload->cell = without_sheet(cell);
  payload->cell_end = without_sheet(cell_end);
  payload->is_range = is_range;
  AstNode* n = make_node(arena, NodeKind::Ref3D);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.ref3d = payload;
  return n;
}

AstNode* make_ref3d(Arena& arena, std::string_view sheet_begin, std::string_view sheet_end, const Reference& cell) {
  return AstNode::make_ref3d_node(arena, sheet_begin, sheet_end, cell, cell, /*is_range=*/false);
}

AstNode* make_ref3d_range(Arena& arena, std::string_view sheet_begin, std::string_view sheet_end, const Reference& cell,
                          const Reference& cell_end) {
  return AstNode::make_ref3d_node(arena, sheet_begin, sheet_end, cell, cell_end, /*is_range=*/true);
}

AstNode* make_external_ref(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet,
                           std::string_view sheet_end, const Reference& cell, const Reference& cell_end,
                           bool is_range) {
  // Heap-allocate the payload for the same reason `make_ref3d` does: the
  // AstNode union has a size budget asserted in ast.h.
  auto* payload = NewExternalPayload<AstNode::ExternalRefPayload>(arena, path, book, sheet);
  if (payload == nullptr || !InternChecked(arena, sheet_end, &payload->sheet_end)) {
    return nullptr;
  }
  payload->name = {};
  // The payload's `sheet` carries the identity; the corner refs are
  // always sheet-less, matching `make_ref3d`.
  payload->cell = without_sheet(cell);
  payload->cell_end = without_sheet(is_range ? cell_end : cell);
  payload->is_range = is_range;
  AstNode* n = AstNode::make_node(arena, NodeKind::ExternalRef);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.external_ref = payload;
  return n;
}

AstNode* make_external_name_ref(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet,
                                std::string_view name) {
  auto* payload = NewExternalPayload<AstNode::ExternalRefPayload>(arena, path, book, sheet);
  if (payload == nullptr || !InternChecked(arena, name, &payload->name)) {
    return nullptr;
  }
  payload->sheet_end = {};
  payload->is_range = false;
  AstNode* n = AstNode::make_node(arena, NodeKind::ExternalRef);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.external_ref = payload;
  return n;
}

AstNode* make_external_structured_ref(Arena& arena, std::string_view path, std::string_view book,
                                      std::string_view sheet, std::string_view table, std::string_view structured) {
  auto* payload = NewExternalPayload<AstNode::ExternalRefPayload>(arena, path, book, sheet);
  if (payload == nullptr || !InternChecked(arena, table, &payload->name) ||
      !InternChecked(arena, structured, &payload->structured)) {
    return nullptr;
  }
  payload->sheet_end = {};
  payload->is_range = false;
  payload->is_table = true;
  AstNode* n = AstNode::make_node(arena, NodeKind::ExternalRef);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.external_ref = payload;
  return n;
}

AstNode* make_structured_ref(Arena& arena, std::string_view table, std::string_view column,
                             StructuredRefModifier modifier) {
  AstNode* n = AstNode::make_node(arena, NodeKind::StructuredRef);
  if (n == nullptr) {
    return nullptr;
  }
  if (!InternChecked(arena, table, &n->data_.structured_ref.table) ||
      !InternChecked(arena, column, &n->data_.structured_ref.column)) {
    return nullptr;
  }
  n->data_.structured_ref.modifier = modifier;
  return n;
}

AstNode* make_name_ref(Arena& arena, std::string_view name) {
  AstNode* n = AstNode::make_node(arena, NodeKind::NameRef);
  if (n == nullptr) {
    return nullptr;
  }
  if (!InternChecked(arena, name, &n->data_.name.name)) {
    return nullptr;
  }
  n->data_.name.sheet = {};
  n->data_.name.sheet_quoted = false;
  return n;
}

AstNode* make_sheet_name_ref(Arena& arena, std::string_view sheet, std::string_view name, bool sheet_quoted) {
  FM_CHECK(!sheet.empty(), "make_sheet_name_ref: sheet must be non-empty");
  AstNode* n = make_name_ref(arena, name);
  if (n == nullptr) {
    return nullptr;
  }
  if (!InternChecked(arena, sheet, &n->data_.name.sheet)) {
    return nullptr;
  }
  n->data_.name.sheet_quoted = sheet_quoted;
  return n;
}

AstNode* make_unary_op(Arena& arena, UnaryOp op, AstNode* operand) {
  FM_CHECK(operand != nullptr, "make_unary_op: operand must be non-null");
  AstNode* n = AstNode::make_node(arena, NodeKind::UnaryOp);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.unary.op = op;
  n->data_.unary.operand = operand;
  return n;
}

int binop_binding_power(BinOp op) noexcept {
  switch (op) {
    case BinOp::Pow:
      return detail::kBpPow;
    case BinOp::Mul:
    case BinOp::Div:
      return detail::kBpMulDiv;
    case BinOp::Add:
    case BinOp::Sub:
      return detail::kBpAddSub;
    case BinOp::Concat:
      return detail::kBpConcat;
    case BinOp::Eq:
    case BinOp::NotEq:
    case BinOp::Lt:
    case BinOp::LtEq:
    case BinOp::Gt:
    case BinOp::GtEq:
      return detail::kBpComparison;
  }
  return detail::kBpComparison;
}

AstNode* make_binary_chain(Arena& arena, const AstNode* const* operands, const BinOp* ops, std::uint32_t arity) {
  FM_CHECK(arity >= 2, "make_binary_chain: a chain requires at least 2 operands");
  FM_CHECK(operands != nullptr && ops != nullptr, "make_binary_chain: operands/ops must be non-null");
  for (std::uint32_t i = 0; i < arity; ++i) {
    FM_CHECK(operands[i] != nullptr, "make_binary_chain: operands must be non-null");
  }
  for (std::uint32_t i = 1; i + 1 < arity; ++i) {
    FM_CHECK(binop_binding_power(ops[i]) == binop_binding_power(ops[0]),
             "make_binary_chain: operators must share one binding power");
  }
  const AstNode* const* copied = CopyChildArray(arena, operands, arity);
  if (copied == nullptr) {
    return nullptr;
  }
  BinOp* copied_ops = arena.create_array<BinOp>(arity - 1U);
  if (copied_ops == nullptr) {
    return nullptr;
  }
  std::memcpy(copied_ops, ops, sizeof(BinOp) * (arity - 1U));
  AstNode* n = AstNode::make_node(arena, NodeKind::BinaryOp);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.binary.operands = copied;
  n->data_.binary.ops = copied_ops;
  n->data_.binary.arity = arity;
  return n;
}

AstNode* make_binary_op(Arena& arena, BinOp op, AstNode* lhs, AstNode* rhs) {
  FM_CHECK(lhs != nullptr && rhs != nullptr, "make_binary_op: lhs/rhs must be non-null");
  const AstNode* operands[2] = {lhs, rhs};
  return make_binary_chain(arena, operands, &op, 2U);
}

AstNode* make_range_chain(Arena& arena, const AstNode* const* operands, const std::uint8_t* spliced,
                          std::uint32_t arity) {
  FM_CHECK(arity >= 2, "make_range_chain: a chain requires at least 2 operands");
  FM_CHECK(operands != nullptr && spliced != nullptr, "make_range_chain: operands/spliced must be non-null");
  for (std::uint32_t i = 0; i < arity; ++i) {
    FM_CHECK(operands[i] != nullptr, "make_range_chain: operands must be non-null");
  }
  const AstNode* const* copied = CopyChildArray(arena, operands, arity);
  if (copied == nullptr) {
    return nullptr;
  }
  std::uint8_t* copied_spliced = arena.create_array<std::uint8_t>(arity - 1U);
  if (copied_spliced == nullptr) {
    return nullptr;
  }
  std::memcpy(copied_spliced, spliced, arity - 1U);
  AstNode* n = AstNode::make_node(arena, NodeKind::RangeOp);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.range_chain.operands = copied;
  n->data_.range_chain.spliced = copied_spliced;
  n->data_.range_chain.arity = arity;
  return n;
}

AstNode* make_range_op(Arena& arena, AstNode* lhs, AstNode* rhs, bool spliced) {
  FM_CHECK(lhs != nullptr && rhs != nullptr, "make_range_op: lhs/rhs must be non-null");
  const AstNode* operands[2] = {lhs, rhs};
  const std::uint8_t flag = spliced ? 1U : 0U;
  return make_range_chain(arena, operands, &flag, 2U);
}

AstNode* make_chain_with_operands(Arena& arena, const AstNode& chain, const AstNode* const* operands) {
  if (chain.kind() == NodeKind::RangeOp) {
    return make_range_chain(arena, operands, chain.data_.range_chain.spliced, chain.data_.range_chain.arity);
  }
  FM_CHECK(chain.kind() == NodeKind::BinaryOp, "make_chain_with_operands: chain must be a BinaryOp or RangeOp");
  return make_binary_chain(arena, operands, chain.data_.binary.ops, chain.data_.binary.arity);
}

void ChainBuilder::push(const AstNode* operand, BinOp link) {
  operands_.push_back(operand);
  links_.push_back(link);
}

void ChainBuilder::append_range(const AstNode& node, BinOp link) {
  if (node.kind() != NodeKind::RangeOp || node.paren_depth() != 0U) {
    push(&node, link);
    return;
  }
  const AstNode::RangeChainPayload& chain = node.data_.range_chain;
  for (std::uint32_t i = 0; i < chain.arity; ++i) {
    push(chain.operands[i], i == 0U ? link : static_cast<BinOp>(chain.spliced[i - 1U]));
  }
}

AstNode* ChainBuilder::close(Arena& arena, std::uint32_t m) {
  const std::uint32_t arity = mark() - m;
  const AstNode* const* operands = operands_.data() + m;
  const BinOp* links = links_.data() + m + 1U;
  AstNode* node = is_range(m) ? make_range_chain(arena, operands, reinterpret_cast<const std::uint8_t*>(links), arity)
                              : make_binary_chain(arena, operands, links, arity);
  operands_.truncate(m);
  links_.truncate(m);
  return node;
}
AstNode* make_union_op(Arena& arena, const AstNode* const* children, std::uint32_t count) {
  FM_CHECK(count >= 2, "make_union_op: union requires at least 2 children");
  FM_CHECK(children != nullptr, "make_union_op: children must be non-null");
  const AstNode* const* copied = CopyChildArray(arena, children, count);
  if (copied == nullptr) {
    return nullptr;
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::UnionOp);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.variadic.children = copied;
  n->data_.variadic.count = count;
  return n;
}

AstNode* make_intersect_op(Arena& arena, AstNode* lhs, AstNode* rhs) {
  FM_CHECK(lhs != nullptr && rhs != nullptr, "make_intersect_op: lhs/rhs must be non-null");
  AstNode* n = AstNode::make_node(arena, NodeKind::IntersectOp);
  if (n == nullptr) {
    return nullptr;
  }
  // Reuse the binary RangePayload slot (same shape: two children).
  n->data_.range.lhs = lhs;
  n->data_.range.rhs = rhs;
  return n;
}

AstNode* make_implicit_intersection(Arena& arena, AstNode* operand) {
  FM_CHECK(operand != nullptr, "make_implicit_intersection: operand must be non-null");
  AstNode* n = AstNode::make_node(arena, NodeKind::ImplicitIntersection);
  if (n == nullptr) {
    return nullptr;
  }
  // Reuse the unary slot; UnaryOp::Plus is just a placeholder discriminator
  // never read by the implicit-intersection accessor.
  n->data_.unary.op = UnaryOp::Plus;
  n->data_.unary.operand = operand;
  return n;
}

AstNode* make_call(Arena& arena, std::string_view name, const AstNode* const* args, std::uint32_t arity) {
  const AstNode* const* copied = nullptr;
  if (arity > 0) {
    FM_CHECK(args != nullptr, "make_call: args must be non-null when arity > 0");
    copied = CopyChildArray(arena, args, arity);
    if (copied == nullptr) {
      return nullptr;
    }
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::Call);
  if (n == nullptr) {
    return nullptr;
  }
  if (!InternChecked(arena, name, &n->data_.call.name)) {
    return nullptr;
  }
  n->data_.call.args = copied;
  n->data_.call.arity = arity;
  return n;
}

AstNode* make_array_literal(Arena& arena, std::uint32_t rows, std::uint32_t cols,
                            const AstNode* const* elems_row_major) {
  FM_CHECK(rows >= 1 && cols >= 1, "make_array_literal: rows and cols must be >= 1");
  FM_CHECK(elems_row_major != nullptr, "make_array_literal: elements must be non-null");
  const std::uint32_t total = rows * cols;
  // Overflow guard: if rows * cols overflows uint32 we cannot represent it.
  FM_CHECK(total / rows == cols, "make_array_literal: rows*cols overflow");
  const AstNode* const* copied = CopyChildArray(arena, elems_row_major, total);
  if (copied == nullptr) {
    return nullptr;
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::ArrayLiteral);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.array.elements = copied;
  n->data_.array.rows = rows;
  n->data_.array.cols = cols;
  return n;
}

AstNode* make_lambda(Arena& arena, const std::string_view* params, std::uint32_t param_count,
                     std::uint32_t optional_count, AstNode* body) {
  FM_CHECK(body != nullptr, "make_lambda: body must be non-null");
  FM_CHECK(optional_count <= param_count, "make_lambda: optional_count must be <= param_count");
  const std::string_view* copied_params = nullptr;
  if (param_count > 0) {
    FM_CHECK(params != nullptr, "make_lambda: params must be non-null when param_count > 0");
    copied_params = CopyNameArray(arena, params, param_count);
    if (copied_params == nullptr) {
      return nullptr;
    }
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::Lambda);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.lambda.params = copied_params;
  n->data_.lambda.param_count = param_count;
  n->data_.lambda.optional_count = optional_count;
  n->data_.lambda.body = body;
  return n;
}

AstNode* make_let_binding(Arena& arena, const std::string_view* names, const AstNode* const* exprs,
                          std::uint32_t binding_count, AstNode* body) {
  FM_CHECK(binding_count >= 1, "make_let_binding: binding_count must be >= 1");
  FM_CHECK(names != nullptr && exprs != nullptr, "make_let_binding: names/exprs must be non-null");
  FM_CHECK(body != nullptr, "make_let_binding: body must be non-null");
  const std::string_view* copied_names = CopyNameArray(arena, names, binding_count);
  if (copied_names == nullptr) {
    return nullptr;
  }
  const AstNode* const* copied_exprs = CopyChildArray(arena, exprs, binding_count);
  if (copied_exprs == nullptr) {
    return nullptr;
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::LetBinding);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.let.names = copied_names;
  n->data_.let.exprs = copied_exprs;
  n->data_.let.binding_count = binding_count;
  n->data_.let.body = body;
  return n;
}

AstNode* make_lambda_call(Arena& arena, AstNode* callee, const AstNode* const* args, std::uint32_t arity) {
  FM_CHECK(callee != nullptr, "make_lambda_call: callee must be non-null");
  const AstNode* const* copied = nullptr;
  if (arity > 0) {
    FM_CHECK(args != nullptr, "make_lambda_call: args must be non-null when arity > 0");
    copied = CopyChildArray(arena, args, arity);
    if (copied == nullptr) {
      return nullptr;
    }
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::LambdaCall);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.lambda_call.callee = callee;
  n->data_.lambda_call.args = copied;
  n->data_.lambda_call.arity = arity;
  return n;
}

AstNode* make_error_literal(Arena& arena, ErrorCode code) {
  AstNode* n = AstNode::make_node(arena, NodeKind::ErrorLiteral);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.error_literal = AstNode::ErrorLiteralPayload{code, nullptr};
  return n;
}

AstNode* make_qualified_ref_error(Arena& arena, std::string_view sheet, bool sheet_quoted) {
  auto* site = arena.create<RefErrorSite>();
  if (site == nullptr || !InternChecked(arena, sheet, &site->sheet)) {
    return nullptr;
  }
  site->form = RefErrorSite::Form::kQualified;
  site->sheet_quoted = sheet_quoted;
  AstNode* n = AstNode::make_node(arena, NodeKind::ErrorLiteral);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.error_literal = AstNode::ErrorLiteralPayload{ErrorCode::Ref, site};
  return n;
}

AstNode* make_external_ref_error(Arena& arena, std::string_view path, std::string_view book, std::string_view sheet,
                                 std::string_view sheet_end) {
  auto* site = arena.create<RefErrorSite>();
  if (site == nullptr || !InternChecked(arena, sheet, &site->sheet) || !InternChecked(arena, path, &site->path) ||
      !InternChecked(arena, book, &site->book) || !InternChecked(arena, sheet_end, &site->sheet_end)) {
    return nullptr;
  }
  site->form = RefErrorSite::Form::kExternal;
  AstNode* n = AstNode::make_node(arena, NodeKind::ErrorLiteral);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.error_literal = AstNode::ErrorLiteralPayload{ErrorCode::Ref, site};
  return n;
}

AstNode* make_dead_sheet_ref_error(Arena& arena, const Reference* first, const Reference* last) {
  auto* site = arena.create<RefErrorSite>();
  if (site == nullptr) {
    return nullptr;
  }
  site->form = RefErrorSite::Form::kDeadSheet;
  site->has_address = first != nullptr;
  if (first != nullptr) {
    site->first = without_sheet(*first);
    site->is_range = last != nullptr;
    site->last = without_sheet(last != nullptr ? *last : *first);
  }
  AstNode* n = AstNode::make_node(arena, NodeKind::ErrorLiteral);
  if (n == nullptr) {
    return nullptr;
  }
  n->data_.error_literal = AstNode::ErrorLiteralPayload{ErrorCode::Ref, site};
  return n;
}

AstNode* make_error_placeholder(Arena& arena) {
  AstNode* n = AstNode::make_node(arena, NodeKind::ErrorPlaceholder);
  if (n == nullptr) {
    return nullptr;
  }
  // No payload: every accessor on this kind is an invariant violation.
  return n;
}

}  // namespace parser
}  // namespace formulon
