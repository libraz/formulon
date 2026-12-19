//
// Unit tests for `AstNode`: factory invocation, accessor round-trips, and
// the storage policy that strings and child arrays are arena-owned.

#include "parser/ast.h"

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <string>
#include <string_view>
#include <type_traits>
#include <vector>

#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/inline_stack.h"
#include "parser/parser.h"
#include "parser/reference.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook_formula_index.h"

namespace formulon {
namespace parser {
namespace {

TEST(AstNodeLayout, TriviallyDestructible) {
  static_assert(std::is_trivially_destructible_v<AstNode>);
  // Runtime echo so the size shows up in the test log for visibility.
  EXPECT_LE(sizeof(AstNode), 64u) << "actual sizeof(AstNode) = " << sizeof(AstNode);
}

TEST(AstNodeLiteral, NumberRoundtrips) {
  Arena a;
  AstNode* n = make_literal(a, Value::number(42.0));
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::Literal);
  EXPECT_TRUE(n->as_literal().is_number());
  EXPECT_EQ(n->as_literal().as_number(), 42.0);
}

TEST(AstNodeLiteral, BlankRoundtrips) {
  Arena a;
  AstNode* n = make_literal(a, Value::blank());
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::Literal);
  EXPECT_TRUE(n->as_literal().is_blank());
}

TEST(AstNodeLiteral, BoolRoundtrips) {
  Arena a;
  AstNode* n = make_literal(a, Value::boolean(true));
  ASSERT_NE(n, nullptr);
  EXPECT_TRUE(n->as_literal().as_boolean());
}

TEST(AstNodeRef, AccessorRoundtripsAndFormatsA1) {
  Arena a;
  Reference r;
  r.col = 0;
  r.row = 0;
  r.col_abs = true;
  r.row_abs = true;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::Ref);
  EXPECT_EQ(format_a1(n->as_ref()), "$A$1");
}

TEST(AstNodeRef, FormatsSheetQualifier) {
  Arena a;
  Reference r;
  r.sheet = "Sheet1";
  r.col = 0;
  r.row = 0;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_a1(n->as_ref()), "Sheet1!A1");
}

TEST(AstNodeRef, FormatsQuotedSheet) {
  Arena a;
  Reference r;
  r.sheet = "Sheet 1";
  r.sheet_quoted = true;
  r.col = 0;
  r.row = 0;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_a1(n->as_ref()), "'Sheet 1'!A1");
}

TEST(AstNodeRef, QuotesAmbiguousSheetNamesWithoutRoundTripHint) {
  Arena a;
  Reference r;
  r.sheet = "2026";
  r.col = 0;
  r.row = 0;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_a1(n->as_ref()), "'2026'!A1");
}

TEST(AstNodeRef, QuotesReservedWordSheetNamesWithoutRoundTripHint) {
  // A sheet named TRUE/FALSE (any ASCII case) tokenizes as a Bool literal
  // before the tokenizer ever looks at a following `!`, so an unquoted
  // spelling re-parses as `(bool true)` followed by a dangling `!`.
  Arena a;
  Reference r;
  r.sheet = "TRUE";
  r.col = 0;
  r.row = 0;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_a1(n->as_ref()), "'TRUE'!A1");

  Reference r2;
  r2.sheet = "false";  // case-insensitive
  r2.col = 0;
  r2.row = 0;
  AstNode* n2 = make_ref(a, r2);
  ASSERT_NE(n2, nullptr);
  EXPECT_EQ(format_a1(n2->as_ref()), "'false'!A1");
}

TEST(AstNodeRef, FormatsMultiLetterColumn) {
  Arena a;
  Reference r;
  r.col = 26;  // AA
  r.row = 0;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_a1(n->as_ref()), "AA1");

  Reference r2;
  r2.col = 16383;  // XFD - last Excel column
  r2.row = 1048575;
  AstNode* n2 = make_ref(a, r2);
  ASSERT_NE(n2, nullptr);
  EXPECT_EQ(format_a1(n2->as_ref()), "XFD1048576");
}

TEST(AstNodeRef, EscapesEmbeddedQuoteInSheetName) {
  Arena a;
  Reference r;
  r.sheet = "It's";
  r.sheet_quoted = true;
  r.col = 0;
  r.row = 0;
  AstNode* n = make_ref(a, r);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(format_a1(n->as_ref()), "'It''s'!A1");
}

TEST(AstNodeStructuredRef, AccessorRoundtripsWithColumn) {
  Arena a;
  AstNode* n = make_structured_ref(a, "Tbl", "Col", StructuredRefModifier::At);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::StructuredRef);
  EXPECT_EQ(n->as_structured_ref_table(), "Tbl");
  EXPECT_EQ(n->as_structured_ref_column(), "Col");
  EXPECT_EQ(n->as_structured_ref_modifier(), StructuredRefModifier::At);
}

TEST(AstNodeStructuredRef, WholeTableHasEmptyColumn) {
  Arena a;
  AstNode* n = make_structured_ref(a, "Tbl", "", StructuredRefModifier::None);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->as_structured_ref_table(), "Tbl");
  EXPECT_TRUE(n->as_structured_ref_column().empty());
  EXPECT_EQ(n->as_structured_ref_modifier(), StructuredRefModifier::None);
}

TEST(AstNodeNameRef, StringInternedToArena) {
  Arena a;
  std::string source("foo");
  AstNode* n = make_name_ref(a, source);
  ASSERT_NE(n, nullptr);
  // Mutate / destroy the source: arena copy must remain intact.
  source[0] = 'X';
  source.clear();
  EXPECT_EQ(n->as_name(), "foo");
}

TEST(AstFactories, RejectNonEmptyInternFailures) {
  const std::string long_text(512, 'x');

  Reference qualified;
  qualified.sheet = long_text;
  {
    Arena arena(256, 256);
    EXPECT_EQ(make_ref(arena, qualified), nullptr);
  }
  {
    Arena arena(256, 256);
    EXPECT_EQ(make_spill_ref(arena, qualified), nullptr);
  }
  {
    Arena arena(256, 256);
    EXPECT_EQ(make_ref3d(arena, long_text, {}, Reference{}), nullptr);
  }
  {
    Arena arena(256, 256);
    EXPECT_EQ(make_external_name_ref(arena, {}, {}, {}, long_text), nullptr);
  }
  {
    Arena arena(256, 256);
    EXPECT_EQ(make_structured_ref(arena, long_text, {}, StructuredRefModifier::None), nullptr);
  }
  {
    Arena arena(256, 256);
    EXPECT_EQ(make_literal(arena, Value::text(long_text)), nullptr);
  }
  {
    Arena arena(256, 256);
    AstNode* body = make_literal(arena, Value::number(1.0));
    ASSERT_NE(body, nullptr);
    const std::string_view params[] = {long_text};
    EXPECT_EQ(make_lambda(arena, params, 1, 0, body), nullptr);
  }
  {
    Arena arena(256, 256);
    AstNode* body = make_literal(arena, Value::number(1.0));
    ASSERT_NE(body, nullptr);
    const std::string_view names[] = {long_text};
    const AstNode* exprs[] = {body};
    EXPECT_EQ(make_let_binding(arena, names, exprs, 1, body), nullptr);
  }
}

TEST(AstFactories, EmptyInternedStringsRemainValid) {
  Arena arena(1024, 1024);
  EXPECT_NE(make_ref(arena, Reference{}), nullptr);
  EXPECT_NE(make_spill_ref(arena, Reference{}), nullptr);
  EXPECT_NE(make_structured_ref(arena, {}, {}, StructuredRefModifier::None), nullptr);
  EXPECT_NE(make_literal(arena, Value::text("")), nullptr);
}

TEST(AstNodeUnaryOp, StoresOpAndOperand) {
  Arena a;
  AstNode* operand = make_literal(a, Value::number(3.0));
  AstNode* n = make_unary_op(a, UnaryOp::Minus, operand);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::UnaryOp);
  EXPECT_EQ(n->as_unary_op(), UnaryOp::Minus);
  EXPECT_EQ(&n->as_unary_operand(), operand);
}

TEST(AstNodeBinaryOp, StoresKindAndChildren) {
  Arena a;
  AstNode* lhs = make_literal(a, Value::number(1.0));
  AstNode* rhs = make_literal(a, Value::number(2.0));
  AstNode* n = make_binary_op(a, BinOp::Add, lhs, rhs);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::BinaryOp);
  EXPECT_EQ(n->as_binary_op(0), BinOp::Add);
  EXPECT_EQ(&n->as_binary_operand(0), lhs);
  EXPECT_EQ(&n->as_binary_operand(1), rhs);
}

TEST(AstNodeRangeOp, AccessorRoundtrips) {
  Arena a;
  Reference ra;
  ra.col = 0;
  ra.row = 0;
  Reference rb;
  rb.col = 1;
  rb.row = 1;
  AstNode* lhs = make_ref(a, ra);
  AstNode* rhs = make_ref(a, rb);
  AstNode* n = make_range_op(a, lhs, rhs, /*spliced=*/false);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::RangeOp);
  EXPECT_EQ(format_a1(n->as_range_operand(0).as_ref()), "A1");
  EXPECT_EQ(format_a1(n->as_range_operand(1).as_ref()), "B2");
}

TEST(AstNodeUnionOp, ChildArrayCopiedToArena) {
  Arena a;
  std::vector<const AstNode*> children;
  children.push_back(make_literal(a, Value::number(1.0)));
  children.push_back(make_literal(a, Value::number(2.0)));
  children.push_back(make_literal(a, Value::number(3.0)));
  AstNode* n = make_union_op(a, children.data(), 3);
  ASSERT_NE(n, nullptr);
  // Mutate the caller-side argv: AST must reference its own copy.
  children[0] = nullptr;
  children.clear();
  ASSERT_EQ(n->as_union_arity(), 3u);
  EXPECT_EQ(n->as_union_child(0).as_literal().as_number(), 1.0);
  EXPECT_EQ(n->as_union_child(2).as_literal().as_number(), 3.0);
}

TEST(AstNodeIntersectOp, AccessorRoundtrips) {
  Arena a;
  AstNode* lhs = make_literal(a, Value::number(1.0));
  AstNode* rhs = make_literal(a, Value::number(2.0));
  AstNode* n = make_intersect_op(a, lhs, rhs);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::IntersectOp);
  EXPECT_EQ(&n->as_intersect_lhs(), lhs);
  EXPECT_EQ(&n->as_intersect_rhs(), rhs);
}

TEST(AstNodeImplicitIntersection, StoresOperand) {
  Arena a;
  AstNode* op = make_literal(a, Value::number(5.0));
  AstNode* n = make_implicit_intersection(a, op);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::ImplicitIntersection);
  EXPECT_EQ(&n->as_implicit_intersection_operand(), op);
}

TEST(AstNodeCall, VariadicArgsCopiedToArena) {
  Arena a;
  std::vector<const AstNode*> args;
  args.push_back(make_literal(a, Value::number(1.0)));
  args.push_back(make_literal(a, Value::number(2.0)));
  args.push_back(make_literal(a, Value::number(3.0)));
  AstNode* n = make_call(a, "SUM", args.data(), 3);
  ASSERT_NE(n, nullptr);
  // Mutate caller's argv after the factory returns: AST must be unaffected.
  args[0] = nullptr;
  args[1] = nullptr;
  args[2] = nullptr;
  EXPECT_EQ(n->kind(), NodeKind::Call);
  EXPECT_EQ(n->as_call_name(), "SUM");
  EXPECT_EQ(n->as_call_arity(), 3u);
  ASSERT_NE(n->as_call_args(), nullptr);
  EXPECT_EQ(n->as_call_args()[0], &n->as_call_arg(0));
  EXPECT_EQ(n->as_call_args()[2], &n->as_call_arg(2));
  EXPECT_EQ(n->as_call_arg(0).as_literal().as_number(), 1.0);
  EXPECT_EQ(n->as_call_arg(2).as_literal().as_number(), 3.0);
}

TEST(AstNodeCall, ZeroArityIsLegal) {
  Arena a;
  AstNode* n = make_call(a, "NOW", nullptr, 0);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->as_call_name(), "NOW");
  EXPECT_EQ(n->as_call_arity(), 0u);
  EXPECT_EQ(n->as_call_args(), nullptr);
}

TEST(AstNodeArrayLiteral, RowMajorAccessorRoundtrips) {
  Arena a;
  std::vector<const AstNode*> elems;
  elems.push_back(make_literal(a, Value::number(1.0)));  // (0,0)
  elems.push_back(make_literal(a, Value::number(2.0)));  // (0,1)
  elems.push_back(make_literal(a, Value::number(3.0)));  // (1,0)
  elems.push_back(make_literal(a, Value::number(4.0)));  // (1,1)
  AstNode* n = make_array_literal(a, 2, 2, elems.data());
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->as_array_rows(), 2u);
  EXPECT_EQ(n->as_array_cols(), 2u);
  EXPECT_EQ(n->as_array_element(0, 0).as_literal().as_number(), 1.0);
  EXPECT_EQ(n->as_array_element(0, 1).as_literal().as_number(), 2.0);
  EXPECT_EQ(n->as_array_element(1, 0).as_literal().as_number(), 3.0);
  EXPECT_EQ(n->as_array_element(1, 1).as_literal().as_number(), 4.0);
}

TEST(AstNodeLambda, ParamsAndBodyRoundtrip) {
  Arena a;
  std::string p0("x");
  std::string p1("y");
  std::vector<std::string_view> params{p0, p1};
  AstNode* body = make_literal(a, Value::number(0.0));
  AstNode* n = make_lambda(a, params.data(), 2, /*optional_count=*/0, body);
  ASSERT_NE(n, nullptr);
  // Mutate caller-side names; the AST should hold its own interned copies.
  p0[0] = 'Z';
  p1.clear();
  EXPECT_EQ(n->as_lambda_param_count(), 2u);
  EXPECT_EQ(n->as_lambda_optional_count(), 0u);
  EXPECT_EQ(n->as_lambda_param(0), "x");
  EXPECT_EQ(n->as_lambda_param(1), "y");
  EXPECT_EQ(&n->as_lambda_body(), body);
}

TEST(AstNodeLambda, ZeroParamsIsLegal) {
  Arena a;
  AstNode* body = make_literal(a, Value::number(7.0));
  AstNode* n = make_lambda(a, nullptr, 0, /*optional_count=*/0, body);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->as_lambda_param_count(), 0u);
  EXPECT_EQ(&n->as_lambda_body(), body);
}

TEST(AstNodeLetBinding, BindingsAndBodyRoundtrip) {
  Arena a;
  std::string n0("x");
  std::string n1("y");
  std::vector<std::string_view> names{n0, n1};
  std::vector<const AstNode*> exprs;
  exprs.push_back(make_literal(a, Value::number(1.0)));
  exprs.push_back(make_literal(a, Value::number(2.0)));
  AstNode* body = make_name_ref(a, "x");
  AstNode* n = make_let_binding(a, names.data(), exprs.data(), 2, body);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->as_let_binding_count(), 2u);
  EXPECT_EQ(n->as_let_binding_name(0), "x");
  EXPECT_EQ(n->as_let_binding_name(1), "y");
  EXPECT_EQ(n->as_let_binding_expr(0).as_literal().as_number(), 1.0);
  EXPECT_EQ(n->as_let_binding_expr(1).as_literal().as_number(), 2.0);
  EXPECT_EQ(&n->as_let_body(), body);
}

TEST(AstNodeLambdaCall, CalleeAndArgsRoundtrip) {
  Arena a;
  AstNode* callee = make_name_ref(a, "myfn");
  std::vector<const AstNode*> args;
  args.push_back(make_literal(a, Value::number(10.0)));
  args.push_back(make_literal(a, Value::number(20.0)));
  AstNode* n = make_lambda_call(a, callee, args.data(), 2);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::LambdaCall);
  EXPECT_EQ(&n->as_lambda_call_callee(), callee);
  EXPECT_EQ(n->as_lambda_call_arity(), 2u);
  ASSERT_NE(n->as_lambda_call_args(), nullptr);
  EXPECT_EQ(n->as_lambda_call_args()[0], &n->as_lambda_call_arg(0));
  EXPECT_EQ(n->as_lambda_call_args()[1], &n->as_lambda_call_arg(1));
  EXPECT_EQ(n->as_lambda_call_arg(0).as_literal().as_number(), 10.0);
  EXPECT_EQ(n->as_lambda_call_arg(1).as_literal().as_number(), 20.0);
}

TEST(AstNodeLambdaCall, ZeroArityBorrowsNoArgumentSlots) {
  Arena a;
  AstNode* n = make_lambda_call(a, make_name_ref(a, "myfn"), nullptr, 0);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->as_lambda_call_arity(), 0U);
  EXPECT_EQ(n->as_lambda_call_args(), nullptr);
}

TEST(AstNodeChildren, VisitsInSourceOrderAndStopsEarly) {
  Arena a;
  AstNode* callee = make_name_ref(a, "fn");
  AstNode* arg0 = make_literal(a, Value::number(10.0));
  AstNode* arg1 = make_literal(a, Value::number(20.0));
  const AstNode* args[] = {arg0, arg1};
  AstNode* lambda_call = make_lambda_call(a, callee, args, 2);

  Reference anchor_ref;
  anchor_ref.row = 2;
  anchor_ref.col = 3;
  AstNode* anchor = make_ref(a, anchor_ref);
  AstNode* computed_spill = make_spill_ref_expr(a, anchor);
  const std::string_view binding_names[] = {"x", "y"};
  const AstNode* binding_exprs[] = {lambda_call, computed_spill};
  AstNode* body = make_literal(a, Value::number(30.0));
  AstNode* let = make_let_binding(a, binding_names, binding_exprs, 2, body);
  ASSERT_NE(let, nullptr);

  std::vector<const AstNode*> seen;
  EXPECT_FALSE(any_child_node(*let, [&](const AstNode& child) {
    seen.push_back(&child);
    return false;
  }));
  ASSERT_EQ(seen.size(), 3u);
  EXPECT_EQ(seen[0], lambda_call);
  EXPECT_EQ(seen[1], computed_spill);
  EXPECT_EQ(seen[2], body);

  seen.clear();
  EXPECT_FALSE(any_child_node(*lambda_call, [&](const AstNode& child) {
    seen.push_back(&child);
    return false;
  }));
  ASSERT_EQ(seen.size(), 3u);
  EXPECT_EQ(seen[0], callee);
  EXPECT_EQ(seen[1], arg0);
  EXPECT_EQ(seen[2], arg1);

  seen.clear();
  EXPECT_FALSE(any_child_node(*computed_spill, [&](const AstNode& child) {
    seen.push_back(&child);
    return false;
  }));
  ASSERT_EQ(seen.size(), 1u);
  EXPECT_EQ(seen[0], anchor);

  std::size_t visits = 0;
  EXPECT_TRUE(any_child_node(*lambda_call, [&](const AstNode&) {
    ++visits;
    return true;
  }));
  EXPECT_EQ(visits, 1u);

  std::vector<const AstNode*> literal_elements;
  literal_elements.push_back(make_literal(a, Value::number(1.0)));
  literal_elements.push_back(make_literal(a, Value::number(2.0)));
  AstNode* array = make_array_literal(a, 1, 2, literal_elements.data());
  ASSERT_NE(array, nullptr);
  seen.clear();
  EXPECT_FALSE(any_child_node(*array, [&](const AstNode& child) {
    seen.push_back(&child);
    return false;
  }));
  ASSERT_EQ(seen.size(), 2u);
  EXPECT_EQ(seen[0], literal_elements[0]);
  EXPECT_EQ(seen[1], literal_elements[1]);
  EXPECT_TRUE(child_range(*array).empty());
}

// The children each kind owns, read through its accessors; array elements are not children here.
// The switch names every kind, so a new kind draws a -Wswitch warning here until the test covers it.
std::vector<const AstNode*> ExpectedChildren(const AstNode& node) {
  std::vector<const AstNode*> out;
  switch (node.kind()) {
    case NodeKind::UnaryOp:
      out.push_back(&node.as_unary_operand());
      break;
    case NodeKind::ImplicitIntersection:
      out.push_back(&node.as_implicit_intersection_operand());
      break;
    case NodeKind::Lambda:
      out.push_back(&node.as_lambda_body());
      break;
    case NodeKind::BinaryOp:
      for (std::uint32_t i = 0; i < node.as_binary_arity(); ++i) {
        out.push_back(&node.as_binary_operand(i));
      }
      break;
    case NodeKind::RangeOp:
      for (std::uint32_t i = 0; i < node.as_range_arity(); ++i) {
        out.push_back(&node.as_range_operand(i));
      }
      break;
    case NodeKind::IntersectOp:
      out.push_back(&node.as_intersect_lhs());
      out.push_back(&node.as_intersect_rhs());
      break;
    case NodeKind::UnionOp:
      for (std::uint32_t i = 0; i < node.as_union_arity(); ++i) {
        out.push_back(&node.as_union_child(i));
      }
      break;
    case NodeKind::Call:
      for (std::uint32_t i = 0; i < node.as_call_arity(); ++i) {
        out.push_back(&node.as_call_arg(i));
      }
      break;
    case NodeKind::LetBinding:
      for (std::uint32_t i = 0; i < node.as_let_binding_count(); ++i) {
        out.push_back(&node.as_let_binding_expr(i));
      }
      out.push_back(&node.as_let_body());
      break;
    case NodeKind::LambdaCall:
      out.push_back(&node.as_lambda_call_callee());
      for (std::uint32_t i = 0; i < node.as_lambda_call_arity(); ++i) {
        out.push_back(&node.as_lambda_call_arg(i));
      }
      break;
    case NodeKind::SpillRef:
      if (node.as_spill_ref_anchor_expr() != nullptr) {
        out.push_back(node.as_spill_ref_anchor_expr());
      }
      break;
    case NodeKind::Literal:
    case NodeKind::Ref:
    case NodeKind::StructuredRef:
    case NodeKind::NameRef:
    case NodeKind::ArrayLiteral:
    case NodeKind::ErrorLiteral:
    case NodeKind::ErrorPlaceholder:
    case NodeKind::Ref3D:
    case NodeKind::ExternalRef:
      break;
  }
  return out;
}

TEST(AstNodeChildren, ChildRangeMatchesEachKindsOwnChildren) {
  Arena arena;
  std::vector<const AstNode*> roots;
  for (const char* formula :
       {"=-A1%", "=@A1:A2", "=LAMBDA(x,x+1)(2)", "=A1:B2 B1:C3", "=SUM((A1,B2),A1:B2:C3)", "={1,2;3,4}+1",
        "=LET(x,1,y,x,x+y)", "=A1#", "=SUM(Jan:Feb!A1)", "=[1]Sheet1!A1", "=Table1[Col]", "=#N/A", "=Name1&\"t\""}) {
    Parser parser(formula, arena);
    const AstNode* root = parser.parse();
    ASSERT_NE(root, nullptr) << formula;
    ASSERT_TRUE(parser.errors().empty()) << formula;
    roots.push_back(root);
  }
  roots.push_back(make_spill_ref_expr(arena, make_name_ref(arena, "anchor")));
  roots.push_back(make_error_placeholder(arena));

  std::vector<bool> kinds_seen(static_cast<std::size_t>(NodeKind::ExternalRef) + 1U, false);
  std::vector<const AstNode*> pending = roots;
  while (!pending.empty()) {
    const AstNode& node = *pending.back();
    pending.pop_back();
    kinds_seen[static_cast<std::size_t>(node.kind())] = true;
    const std::vector<const AstNode*> want = ExpectedChildren(node);
    const ChildRange range = child_range(node);
    ASSERT_EQ(range.size(), want.size()) << static_cast<int>(node.kind());
    EXPECT_EQ(range.empty(), want.empty());
    std::vector<const AstNode*> iterated;
    for (const AstNode& child : range) {
      iterated.push_back(&child);
    }
    EXPECT_EQ(iterated, want) << static_cast<int>(node.kind());
    for (std::uint32_t i = 0; i < range.size(); ++i) {
      EXPECT_EQ(&range[i], want[i]);
    }
    any_child_node(node, [&](const AstNode& child) {
      pending.push_back(&child);
      return false;
    });
  }
  for (std::size_t kind = 0; kind < kinds_seen.size(); ++kind) {
    EXPECT_TRUE(kinds_seen[kind]) << "kind " << kind;
  }
}

// Entries stay contiguous and in order through the move to the heap, after truncation inside it, and after a
// truncation that empties it.
TEST(InlineStack, EntriesStayContiguousAcrossTheMoveToTheHeap) {
  detail::InlineStack<std::uint32_t> stack;
  const auto expect_prefix = [&stack](std::uint32_t count) {
    ASSERT_EQ(stack.size(), count);
    for (std::uint32_t i = 0; i < count; ++i) {
      EXPECT_EQ(stack.data()[i], i) << i;
    }
  };
  for (std::uint32_t i = 0; i < 100U; ++i) {
    stack.push_back(i);
    ASSERT_EQ(stack.back(), i);
  }
  expect_prefix(100U);
  stack.truncate(20U);
  expect_prefix(20U);
  for (std::uint32_t i = 20; i < 40U; ++i) {
    stack.push_back(i);
  }
  expect_prefix(40U);
  stack.pop_back();
  expect_prefix(39U);
  stack.truncate(0U);
  EXPECT_TRUE(stack.empty());
  for (std::uint32_t i = 0; i < 33U; ++i) {
    stack.push_back(i);
  }
  expect_prefix(33U);
}

TEST(AstNodeChildren, ArrayElementsRemainVisibleToConsumers) {
  Arena a;
  AstNode* name = make_name_ref(a, "Target");
  AstNode* qualified_callee = make_sheet_name_ref(a, "Sheet1", "SUM", false);
  AstNode* qualified_call = make_lambda_call(a, qualified_callee, nullptr, 0);
  const AstNode* elements[] = {name, qualified_call};
  AstNode* array = make_array_literal(a, 1, 2, elements);
  ASSERT_NE(array, nullptr);

  EXPECT_TRUE(::formulon::references_any_name(*array, {"Target"}));
  // Which qualified calls are built-ins depends on the entry profile's host.
  const ::formulon::eval::ScopedEvalProfile profile_scope(::formulon::default_excel_profile());
  EXPECT_EQ(::formulon::eval::find_qualified_builtin_call(*array), qualified_callee);
}

TEST(AstNodeErrorLiteral, AccessorRoundtrips) {
  Arena a;
  AstNode* n = make_error_literal(a, ErrorCode::Div0);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::ErrorLiteral);
  EXPECT_EQ(n->as_error_literal(), ErrorCode::Div0);
}

TEST(AstNodeErrorPlaceholder, FactoryReturnsCorrectKind) {
  Arena a;
  AstNode* n = make_error_placeholder(a);
  ASSERT_NE(n, nullptr);
  EXPECT_EQ(n->kind(), NodeKind::ErrorPlaceholder);
  // No payload accessor; default range is zero-initialised.
  EXPECT_EQ(n->range().start, 0u);
  EXPECT_EQ(n->range().end, 0u);
}

TEST(AstNodeRange, SetRangeIsRoundTripped) {
  Arena a;
  AstNode* n = make_literal(a, Value::number(1.0));
  ASSERT_NE(n, nullptr);
  TextRange r;
  r.start = 5;
  r.end = 10;
  r.line = 2;
  r.column = 3;
  n->set_range(r);
  EXPECT_EQ(n->range().start, 5u);
  EXPECT_EQ(n->range().end, 10u);
  EXPECT_EQ(n->range().line, 2u);
  EXPECT_EQ(n->range().column, 3u);
}

bool OtherSheet(std::string_view formula, std::string_view own) {
  static Arena arena;
  Parser p(formula, arena);
  const AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << formula;
  EXPECT_TRUE(p.errors().empty()) << formula;
  return root != nullptr && references_other_sheet(*root, own);
}

TEST(AstReferencesOtherSheet, QualifiedReferences) {
  EXPECT_TRUE(OtherSheet("Sheet1!$A$1>0", "Sheet2"));
  EXPECT_TRUE(OtherSheet("SUM(Sheet1!A:A)>0", "Sheet2"));
  EXPECT_TRUE(OtherSheet("Sheet1:Sheet3!A1", "Sheet2"));
  EXPECT_FALSE(OtherSheet("$A$1>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("sheet2!$A$1>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("Sheet2:Sheet2!A1", "Sheet2"));
}

TEST(AstReferencesOtherSheet, NamesExternalBooksAndIndirectDoNotCount) {
  EXPECT_FALSE(OtherSheet("Nm>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("Sheet1!Nm>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("INDIRECT(\"Sheet1!A1\")>0", "Sheet2"));
}

TEST(AstReferencesOtherSheet, ExternalBookReferencesCount) {
  EXPECT_TRUE(OtherSheet("[1]Data!A1>0", "Sheet2"));
  EXPECT_TRUE(OtherSheet("'/d/[S2.xlsx]A'!A1>0", "Sheet2"));
  EXPECT_TRUE(OtherSheet("'/d/[S2.xlsx]A'!#REF!>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("[0]!Nm>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("'/d/S1.xlsx'!Nm>0", "Sheet2"));
}

TEST(AstReferencesOtherSheet, CollapsedReferenceSites) {
  EXPECT_TRUE(OtherSheet("#REF!$A$1>0", "Sheet2"));
  EXPECT_TRUE(OtherSheet("Sheet1!#REF!>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("Sheet2!#REF!>0", "Sheet2"));
  EXPECT_FALSE(OtherSheet("#REF!>0", "Sheet2"));
}

bool CallsVolatile(std::string_view formula) {
  static Arena arena;
  Parser p(formula, arena);
  const AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << formula;
  EXPECT_TRUE(p.errors().empty()) << formula;
  return root != nullptr && calls_volatile_function(*root);
}

// Measured on Mac Excel 16.118: a volatile call evaluation never reaches still marks the formula.
TEST(AstCallsVolatileFunction, EveryCallInTheTreeCounts) {
  for (const char* formula : {"NOW()", "sum(1,offset(A1,1,1))", "LET(x,NOW(),1)", "LET(x,RAND(),y,x,1)",
                              "IF(FALSE,NOW(),1)", "LAMBDA(x,NOW())(1)", "LET(f,LAMBDA(x,NOW()),1)",
                              "LET(f,LAMBDA(x,NOW()),f(1))", "A1:INDEX(B1:B3,RANDBETWEEN(1,3))"}) {
    EXPECT_TRUE(CallsVolatile(formula)) << formula;
  }
}

TEST(AstCallsVolatileFunction, NamesAndFunctionValuesDoNotCount) {
  for (const char* formula : {"SUM(1,2)", "Clock+1", "MAP(A1:A2,INDIRECT)", "NOSUCHFN(1)", "\"NOW()\""}) {
    EXPECT_FALSE(CallsVolatile(formula)) << formula;
  }
}

}  // namespace
}  // namespace parser
}  // namespace formulon
