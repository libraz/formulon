//
// AST factories and per-kind accessor implementations. Storage policy: every
// pointer array and every string view stored in the AST lives in the arena
// passed to the factory, so the caller's source buffers and argv arrays may
// be released or mutated after the call returns.

#include "parser/ast.h"

#include <array>
#include <cstddef>
#include <cstring>
#include <string>
#include <string_view>
#include <vector>

#include "parser/parser_detail.h"
#include "parser/reference.h"
#include "parser/token.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/expected.h"  // FM_CHECK
#include "utils/strings.h"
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

std::uint64_t ChildCount(const AstNode& node) {
  switch (node.kind()) {
    case NodeKind::UnaryOp:
    case NodeKind::ImplicitIntersection:
    case NodeKind::Lambda:
      return 1;
    case NodeKind::BinaryOp:
      return node.as_binary_arity();
    case NodeKind::RangeOp:
      return node.as_range_arity();
    case NodeKind::IntersectOp:
      return 2;
    case NodeKind::UnionOp:
      return node.as_union_arity();
    case NodeKind::Call:
      return node.as_call_arity();
    case NodeKind::ArrayLiteral:
      return static_cast<std::uint64_t>(node.as_array_rows()) * node.as_array_cols();
    case NodeKind::LetBinding:
      return static_cast<std::uint64_t>(node.as_let_binding_count()) + 1;
    case NodeKind::LambdaCall:
      return static_cast<std::uint64_t>(node.as_lambda_call_arity()) + 1;
    case NodeKind::SpillRef:
      // A written-out anchor is a leaf; a computed one owns the
      // sub-expression that names its cell.
      return node.as_spill_ref_anchor_expr() != nullptr ? 1 : 0;
    case NodeKind::Literal:
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      return 0;
  }
  return 0;
}

const AstNode& ChildAt(const AstNode& node, std::uint64_t index) {
  switch (node.kind()) {
    case NodeKind::UnaryOp:
      return node.as_unary_operand();
    case NodeKind::ImplicitIntersection:
      return node.as_implicit_intersection_operand();
    case NodeKind::Lambda:
      return node.as_lambda_body();
    case NodeKind::BinaryOp:
      return node.as_binary_operand(static_cast<std::uint32_t>(index));
    case NodeKind::RangeOp:
      return node.as_range_operand(static_cast<std::uint32_t>(index));
    case NodeKind::IntersectOp:
      return index == 0 ? node.as_intersect_lhs() : node.as_intersect_rhs();
    case NodeKind::UnionOp:
      return node.as_union_child(static_cast<std::uint32_t>(index));
    case NodeKind::Call:
      return node.as_call_arg(static_cast<std::uint32_t>(index));
    case NodeKind::ArrayLiteral: {
      const std::uint32_t cols = node.as_array_cols();
      return node.as_array_element(static_cast<std::uint32_t>(index / cols), static_cast<std::uint32_t>(index % cols));
    }
    case NodeKind::LetBinding: {
      const std::uint32_t bindings = node.as_let_binding_count();
      return index < bindings ? node.as_let_binding_expr(static_cast<std::uint32_t>(index)) : node.as_let_body();
    }
    case NodeKind::LambdaCall:
      return index == 0 ? node.as_lambda_call_callee() : node.as_lambda_call_arg(static_cast<std::uint32_t>(index - 1));
    case NodeKind::SpillRef:
      if (const AstNode* anchor = node.as_spill_ref_anchor_expr(); anchor != nullptr) {
        return *anchor;
      }
      break;
    case NodeKind::Literal:
    case NodeKind::Ref:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
      break;
  }
  FM_CHECK(false, "AstNode child requested from a leaf");
  return node;
}

struct DepthFrame {
  const AstNode* node;
  std::uint64_t next_child;
  std::uint64_t child_count;
};

// Fixed-capacity stack with the vector subset DepthWithinLimit uses; the caller
// never pushes past kMaxFormulaAstDepth frames.
struct FixedFrameStack {
  std::array<DepthFrame, kMaxFormulaAstDepth> frames;
  std::size_t count = 0;

  bool empty() const noexcept { return count == 0; }
  std::size_t size() const noexcept { return count; }
  DepthFrame& back() noexcept { return frames[count - 1]; }
  void push_back(const DepthFrame& frame) noexcept { frames[count++] = frame; }
  void pop_back() noexcept { --count; }
};

template <typename Stack>
bool DepthWithinLimit(Stack& stack, const AstNode& root, std::uint32_t max_depth) {
  stack.push_back(DepthFrame{&root, 0, ChildCount(root)});
  while (!stack.empty()) {
    DepthFrame& frame = stack.back();
    if (frame.next_child == frame.child_count) {
      stack.pop_back();
      continue;
    }
    const AstNode& child = ChildAt(*frame.node, frame.next_child++);
    if (stack.size() >= max_depth) {
      return false;
    }
    stack.push_back(DepthFrame{&child, 0, ChildCount(child)});
  }
  return true;
}

}  // namespace

namespace detail {

std::uint32_t ast_child_count(const AstNode& node) {
  return static_cast<std::uint32_t>(ChildCount(node));
}

const AstNode& ast_child_at(const AstNode& node, std::uint32_t index) {
  return ChildAt(node, index);
}

}  // namespace detail

bool ast_depth_within_limit(const AstNode& root, std::uint32_t max_depth) {
  if (max_depth == 0) {
    return false;
  }
  // The formula-depth limit walks a fixed stack array; a larger requested limit uses a vector.
  if (max_depth <= kMaxFormulaAstDepth) {
    FixedFrameStack stack;
    return DepthWithinLimit(stack, root, max_depth);
  }
  std::vector<DepthFrame> stack;
  return DepthWithinLimit(stack, root, max_depth);
}

const AstNode* first_node_past_excel_nesting(const AstNode& root) {
  struct Frame {
    const AstNode* node;
    std::uint64_t next_child;
    std::uint64_t child_count;
    std::uint32_t calls;   // functions along the path, this node included
    std::uint32_t parens;  // grouping parentheses along the path, this node's included
  };
  const auto enter = [](const AstNode& node, std::uint32_t calls, std::uint32_t parens) {
    const NodeKind kind = node.kind();
    const bool function = (kind == NodeKind::Call && trim_ref_call_mode(node) == TrimRefMode::None) ||
                          kind == NodeKind::Lambda || kind == NodeKind::LetBinding;
    return Frame{&node, 0, ChildCount(node), calls + (function ? 1U : 0U), parens + node.paren_depth()};
  };
  const auto past = [](const Frame& frame) {
    return frame.calls > kMaxFunctionNesting || frame.parens > kMaxGroupingParenDepth;
  };
  std::vector<Frame> stack;
  stack.push_back(enter(root, 0, 0));
  if (past(stack.back())) {
    return &root;
  }
  while (!stack.empty()) {
    Frame& frame = stack.back();
    if (frame.next_child == frame.child_count) {
      stack.pop_back();
      continue;
    }
    const AstNode& child = ChildAt(*frame.node, frame.next_child++);
    const Frame next = enter(child, frame.calls, frame.parens);
    if (past(next)) {
      return &child;
    }
    stack.push_back(next);
  }
  return nullptr;
}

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
  operands_.resize(m);
  links_.resize(m);
  return node;
}

std::uint32_t range_token_width(const AstNode& range, std::uint32_t i) noexcept {
  if (i + 1U >= range.as_range_arity()) {
    return 1U;
  }
  if (range.as_range_spliced(i)) {
    return 2U;
  }
  const AstNode& first = range.as_range_operand(i);
  const AstNode& second = range.as_range_operand(i + 1U);
  // A corner written in parentheses stands alone.
  if (first.kind() != NodeKind::Ref || second.kind() != NodeKind::Ref || first.paren_depth() != 0U ||
      second.paren_depth() != 0U) {
    return 1U;
  }
  const Reference& a = first.as_ref();
  const Reference& b = second.as_ref();
  const bool cells = !a.is_full_col && !a.is_full_row && !b.is_full_col && !b.is_full_row;
  return cells && b.sheet.empty() ? 2U : 1U;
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

// ---------------------------------------------------------------------------
// Accessors
// ---------------------------------------------------------------------------

const Value& AstNode::as_literal() const {
  FM_CHECK(kind_ == NodeKind::Literal, "AstNode::as_literal on non-Literal");
  return data_.literal;
}

const Reference& AstNode::as_ref() const {
  FM_CHECK(kind_ == NodeKind::Ref, "AstNode::as_ref on non-Ref");
  return data_.ref;
}

const Reference& AstNode::as_spill_ref() const {
  FM_CHECK(kind_ == NodeKind::SpillRef, "AstNode::as_spill_ref on non-SpillRef");
  FM_CHECK(data_.spill_ref.anchor_expr == nullptr, "AstNode::as_spill_ref on a computed anchor");
  return data_.spill_ref.anchor;
}

const AstNode* AstNode::as_spill_ref_anchor_expr() const {
  FM_CHECK(kind_ == NodeKind::SpillRef, "AstNode::as_spill_ref_anchor_expr on non-SpillRef");
  return data_.spill_ref.anchor_expr;
}

std::string_view AstNode::as_ref3d_sheet_begin() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_sheet_begin on non-Ref3D");
  return data_.ref3d->sheet_begin;
}

std::string_view AstNode::as_ref3d_sheet_end() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_sheet_end on non-Ref3D");
  return data_.ref3d->sheet_end;
}

const Reference& AstNode::as_ref3d_cell() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_cell on non-Ref3D");
  return data_.ref3d->cell;
}

const Reference& AstNode::as_ref3d_cell_end() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_cell_end on non-Ref3D");
  return data_.ref3d->cell_end;
}

std::vector<const AstNode*> child_nodes(const AstNode& node) {
  std::vector<const AstNode*> out;
  // Preserve the historical API contract: array elements are not returned,
  // even though any_child_node visits them for consumers that need a full
  // direct-child scan.
  if (node.kind() == NodeKind::ArrayLiteral) {
    return out;
  }
  any_child_node(node, [&](const AstNode& child) {
    out.push_back(&child);
    return false;
  });
  return out;
}

bool is_self_book_name_ref(const AstNode& node) noexcept {
  return node.kind() == NodeKind::ExternalRef && node.as_external_ref_book() == detail::kSelfBookIndex &&
         node.as_external_ref_path().empty() && node.as_external_ref_sheet().empty() &&
         !node.as_external_ref_name().empty();
}

bool is_book_scope_external_name(const AstNode& node) noexcept {
  return node.kind() == NodeKind::ExternalRef && node.as_external_ref_sheet().empty() &&
         !node.as_external_ref_name().empty() && node.as_external_ref_structured().empty();
}

bool is_external_name_call(const AstNode& node) noexcept {
  return node.kind() == NodeKind::LambdaCall && is_book_scope_external_name(node.as_lambda_call_callee()) &&
         !is_self_book_name_ref(node.as_lambda_call_callee());
}

bool references_other_sheet(const AstNode& root, std::string_view own_sheet,
                            const std::vector<std::string>* sheet_list) {
  const auto other = [&](std::string_view sheet) {
    if (sheet.empty()) {
      return false;
    }
    if (sheet_list == nullptr) {
      return !sheet_names::equal(sheet, own_sheet);
    }
    const std::size_t index = sheet_names::resolve(*sheet_list, sheet);
    return index == sheet_names::kNotFound || (*sheet_list)[index] != own_sheet;
  };
  switch (root.kind()) {
    case NodeKind::Ref:
      return other(root.as_ref().sheet);
    case NodeKind::SpillRef:
      if (root.as_spill_ref_anchor_expr() == nullptr) {
        return other(root.as_spill_ref().sheet);
      }
      break;
    case NodeKind::Ref3D:
      return other(root.as_ref3d_sheet_begin()) || other(root.as_ref3d_sheet_end());
    case NodeKind::ExternalRef:
      return !is_self_book_name_ref(root) && !is_book_scope_external_name(root);
    case NodeKind::ErrorLiteral:
      if (const RefErrorSite* site = root.as_ref_error_site(); site != nullptr) {
        return site->form == RefErrorSite::Form::kDeadSheet || site->form == RefErrorSite::Form::kExternal ||
               (site->form == RefErrorSite::Form::kQualified && other(site->sheet));
      }
      return false;
    default:
      break;
  }
  return any_child_node(root,
                        [&](const AstNode& child) { return references_other_sheet(child, own_sheet, sheet_list); });
}

bool is_cellref_shaped_function_name(std::string_view lexeme) noexcept {
  return strings::case_insensitive_eq(lexeme, "LOG10");
}

std::string_view trim_ref_function_name(TrimRefMode mode) noexcept {
  switch (mode) {
    case TrimRefMode::Leading:
      return "_TRO_LEADING";
    case TrimRefMode::Trailing:
      return "_TRO_TRAILING";
    case TrimRefMode::Both:
      return "_TRO_ALL";
    case TrimRefMode::None:
      break;
  }
  return {};
}

TrimRefMode trim_ref_call_mode(const AstNode& node) noexcept {
  if (node.kind() != NodeKind::Call || node.as_call_arity() != 1U) {
    return TrimRefMode::None;
  }
  for (const TrimRefMode mode : {TrimRefMode::Leading, TrimRefMode::Trailing, TrimRefMode::Both}) {
    if (strings::case_insensitive_eq(node.as_call_name(), trim_ref_function_name(mode))) {
      return mode;
    }
  }
  return TrimRefMode::None;
}

bool is_spill_anchor(const AstNode& node) noexcept {
  switch (node.kind()) {
    case NodeKind::Ref:
      return !node.as_ref().is_full_col && !node.as_ref().is_full_row;
    case NodeKind::Call:
    case NodeKind::NameRef:
      return true;
    case NodeKind::ErrorLiteral:
      return node.as_error_literal() == ErrorCode::Ref;
    default:
      return false;
  }
}

bool is_volatile_function_name(std::string_view name) noexcept {
  static constexpr std::string_view kVolatile[] = {"CELL", "FORMULATEXT", "INDIRECT",  "INFO",  "NOW",    "OFFSET",
                                                   "RAND", "RANDBETWEEN", "RANDARRAY", "SHEET", "SHEETS", "TODAY"};
  for (const std::string_view candidate : kVolatile) {
    if (strings::case_insensitive_eq(name, candidate)) {
      return true;
    }
  }
  return false;
}

bool is_dynamic_reference_function_name(std::string_view name) noexcept {
  // `INDIRECT` builds its reference from text and `OFFSET` derives one from a
  // base plus runtime displacements; every other volatile function reads the
  // host environment or a reference its caller spelled out.
  return strings::case_insensitive_eq(name, "INDIRECT") || strings::case_insensitive_eq(name, "OFFSET");
}

std::string_view AstNode::as_external_ref_book() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_book on non-ExternalRef");
  return data_.external_ref->book;
}

std::string_view AstNode::as_external_ref_path() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_path on non-ExternalRef");
  return data_.external_ref->path;
}

std::string_view AstNode::as_external_ref_sheet() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_sheet on non-ExternalRef");
  return data_.external_ref->sheet;
}

std::string_view AstNode::as_external_ref_sheet_end() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_sheet_end on non-ExternalRef");
  return data_.external_ref->sheet_end;
}

std::string_view AstNode::as_external_ref_name() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_name on non-ExternalRef");
  return data_.external_ref->name;
}

std::string_view AstNode::as_external_ref_structured() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_structured on non-ExternalRef");
  return data_.external_ref->structured;
}

const Reference& AstNode::as_external_ref_cell() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_cell on non-ExternalRef");
  return data_.external_ref->cell;
}

const Reference& AstNode::as_external_ref_cell_end() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_cell_end on non-ExternalRef");
  return data_.external_ref->cell_end;
}

bool AstNode::as_external_ref_is_range() const {
  FM_CHECK(kind_ == NodeKind::ExternalRef, "AstNode::as_external_ref_is_range on non-ExternalRef");
  return data_.external_ref->is_range;
}

bool AstNode::as_ref3d_is_range() const {
  FM_CHECK(kind_ == NodeKind::Ref3D, "AstNode::as_ref3d_is_range on non-Ref3D");
  return data_.ref3d->is_range;
}

std::string_view AstNode::as_structured_ref_table() const {
  FM_CHECK(kind_ == NodeKind::StructuredRef, "AstNode::as_structured_ref_table on non-StructuredRef");
  return data_.structured_ref.table;
}

std::string_view AstNode::as_structured_ref_column() const {
  FM_CHECK(kind_ == NodeKind::StructuredRef, "AstNode::as_structured_ref_column on non-StructuredRef");
  return data_.structured_ref.column;
}

StructuredRefModifier AstNode::as_structured_ref_modifier() const {
  FM_CHECK(kind_ == NodeKind::StructuredRef, "AstNode::as_structured_ref_modifier on non-StructuredRef");
  return data_.structured_ref.modifier;
}

std::string_view AstNode::as_name() const {
  FM_CHECK(kind_ == NodeKind::NameRef, "AstNode::as_name on non-NameRef");
  return data_.name.name;
}

std::string_view AstNode::as_name_sheet() const {
  FM_CHECK(kind_ == NodeKind::NameRef, "AstNode::as_name_sheet on non-NameRef");
  return data_.name.sheet;
}

bool AstNode::as_name_sheet_quoted() const {
  FM_CHECK(kind_ == NodeKind::NameRef, "AstNode::as_name_sheet_quoted on non-NameRef");
  return data_.name.sheet_quoted;
}

UnaryOp AstNode::as_unary_op() const {
  FM_CHECK(kind_ == NodeKind::UnaryOp, "AstNode::as_unary_op on non-UnaryOp");
  return data_.unary.op;
}

const AstNode& AstNode::as_unary_operand() const {
  FM_CHECK(kind_ == NodeKind::UnaryOp, "AstNode::as_unary_operand on non-UnaryOp");
  return *data_.unary.operand;
}

std::uint32_t AstNode::as_binary_arity() const {
  FM_CHECK(kind_ == NodeKind::BinaryOp, "AstNode::as_binary_arity on non-BinaryOp");
  return data_.binary.arity;
}

const AstNode& AstNode::as_binary_operand(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::BinaryOp, "AstNode::as_binary_operand on non-BinaryOp");
  FM_CHECK(i < data_.binary.arity, "AstNode::as_binary_operand index out of range");
  return *data_.binary.operands[i];
}

BinOp AstNode::as_binary_op(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::BinaryOp, "AstNode::as_binary_op on non-BinaryOp");
  FM_CHECK(i + 1U < data_.binary.arity, "AstNode::as_binary_op index out of range");
  return data_.binary.ops[i];
}

std::uint32_t AstNode::as_range_arity() const {
  FM_CHECK(kind_ == NodeKind::RangeOp, "AstNode::as_range_arity on non-RangeOp");
  return data_.range_chain.arity;
}

const AstNode& AstNode::as_range_operand(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::RangeOp, "AstNode::as_range_operand on non-RangeOp");
  FM_CHECK(i < data_.range_chain.arity, "AstNode::as_range_operand index out of range");
  return *data_.range_chain.operands[i];
}

bool AstNode::as_range_spliced(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::RangeOp, "AstNode::as_range_spliced on non-RangeOp");
  FM_CHECK(i + 1U < data_.range_chain.arity, "AstNode::as_range_spliced index out of range");
  return data_.range_chain.spliced[i] != 0U;
}

std::uint32_t AstNode::as_union_arity() const {
  FM_CHECK(kind_ == NodeKind::UnionOp, "AstNode::as_union_arity on non-UnionOp");
  return data_.variadic.count;
}

const AstNode& AstNode::as_union_child(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::UnionOp, "AstNode::as_union_child on non-UnionOp");
  FM_CHECK(i < data_.variadic.count, "AstNode::as_union_child index out of range");
  return *data_.variadic.children[i];
}

const AstNode& AstNode::as_intersect_lhs() const {
  FM_CHECK(kind_ == NodeKind::IntersectOp, "AstNode::as_intersect_lhs on non-IntersectOp");
  return *data_.range.lhs;
}

const AstNode& AstNode::as_intersect_rhs() const {
  FM_CHECK(kind_ == NodeKind::IntersectOp, "AstNode::as_intersect_rhs on non-IntersectOp");
  return *data_.range.rhs;
}

const AstNode& AstNode::as_implicit_intersection_operand() const {
  FM_CHECK(kind_ == NodeKind::ImplicitIntersection,
           "AstNode::as_implicit_intersection_operand on non-ImplicitIntersection");
  return *data_.unary.operand;
}

std::string_view AstNode::as_call_name() const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_name on non-Call");
  return data_.call.name;
}

std::uint32_t AstNode::as_call_arity() const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_arity on non-Call");
  return data_.call.arity;
}

const AstNode* const* AstNode::as_call_args() const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_args on non-Call");
  return data_.call.args;
}

const AstNode& AstNode::as_call_arg(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::Call, "AstNode::as_call_arg on non-Call");
  FM_CHECK(i < data_.call.arity, "AstNode::as_call_arg index out of range");
  return *data_.call.args[i];
}

std::uint32_t AstNode::as_array_rows() const {
  FM_CHECK(kind_ == NodeKind::ArrayLiteral, "AstNode::as_array_rows on non-ArrayLiteral");
  return data_.array.rows;
}

std::uint32_t AstNode::as_array_cols() const {
  FM_CHECK(kind_ == NodeKind::ArrayLiteral, "AstNode::as_array_cols on non-ArrayLiteral");
  return data_.array.cols;
}

const AstNode& AstNode::as_array_element(std::uint32_t row, std::uint32_t col) const {
  FM_CHECK(kind_ == NodeKind::ArrayLiteral, "AstNode::as_array_element on non-ArrayLiteral");
  FM_CHECK(row < data_.array.rows && col < data_.array.cols, "AstNode::as_array_element index out of range");
  return *data_.array.elements[row * data_.array.cols + col];
}

std::uint32_t AstNode::as_lambda_param_count() const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_param_count on non-Lambda");
  return data_.lambda.param_count;
}

std::uint32_t AstNode::as_lambda_optional_count() const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_optional_count on non-Lambda");
  return data_.lambda.optional_count;
}

std::string_view AstNode::as_lambda_param(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_param on non-Lambda");
  FM_CHECK(i < data_.lambda.param_count, "AstNode::as_lambda_param index out of range");
  return data_.lambda.params[i];
}

const AstNode& AstNode::as_lambda_body() const {
  FM_CHECK(kind_ == NodeKind::Lambda, "AstNode::as_lambda_body on non-Lambda");
  return *data_.lambda.body;
}

std::uint32_t AstNode::as_let_binding_count() const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_binding_count on non-LetBinding");
  return data_.let.binding_count;
}

std::string_view AstNode::as_let_binding_name(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_binding_name on non-LetBinding");
  FM_CHECK(i < data_.let.binding_count, "AstNode::as_let_binding_name index out of range");
  return data_.let.names[i];
}

const AstNode& AstNode::as_let_binding_expr(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_binding_expr on non-LetBinding");
  FM_CHECK(i < data_.let.binding_count, "AstNode::as_let_binding_expr index out of range");
  return *data_.let.exprs[i];
}

const AstNode& AstNode::as_let_body() const {
  FM_CHECK(kind_ == NodeKind::LetBinding, "AstNode::as_let_body on non-LetBinding");
  return *data_.let.body;
}

const AstNode& AstNode::as_lambda_call_callee() const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_callee on non-LambdaCall");
  return *data_.lambda_call.callee;
}

std::uint32_t AstNode::as_lambda_call_arity() const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_arity on non-LambdaCall");
  return data_.lambda_call.arity;
}

const AstNode* const* AstNode::as_lambda_call_args() const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_args on non-LambdaCall");
  return data_.lambda_call.args;
}

const AstNode& AstNode::as_lambda_call_arg(std::uint32_t i) const {
  FM_CHECK(kind_ == NodeKind::LambdaCall, "AstNode::as_lambda_call_arg on non-LambdaCall");
  FM_CHECK(i < data_.lambda_call.arity, "AstNode::as_lambda_call_arg index out of range");
  return *data_.lambda_call.args[i];
}

ErrorCode AstNode::as_error_literal() const {
  FM_CHECK(kind_ == NodeKind::ErrorLiteral, "AstNode::as_error_literal on non-ErrorLiteral");
  return data_.error_literal.code;
}

const RefErrorSite* AstNode::as_ref_error_site() const {
  FM_CHECK(kind_ == NodeKind::ErrorLiteral, "AstNode::as_ref_error_site on non-ErrorLiteral");
  return data_.error_literal.site;
}

}  // namespace parser
}  // namespace formulon
