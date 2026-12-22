//
// Tests for `shift_refs` (generic walker), `shift_relative_refs` (the
// historical relative-shift wrapper), and the integration with the
// sheet-structure transforms.

#include "parser/ast_shift.h"

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "parser/ref_transforms.h"
#include "parser/reference.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {
namespace {

// Helper: parse `src`, return root and accumulate any errors. The arena
// must outlive the returned pointer.
const AstNode* ParseOrNull(std::string_view src, Arena& arena) {
  Parser p(src, arena);
  AstNode* root = p.parse();
  if (!p.errors().empty()) {
    return nullptr;
  }
  return root;
}

const AstNode* MakeTooDeepAst(Arena& arena) {
  AstNode* node = make_literal(arena, Value::number(1));
  for (std::uint32_t depth = 1; depth <= kMaxFormulaAstDepth; ++depth) {
    node = make_unary_op(arena, UnaryOp::Plus, node);
  }
  return node;
}

// Maps every 3-D span onto its begin sheet, optionally asking the walker to
// spell the result as a single-sheet reference.
class SpanToBeginTransform final : public RefTransform {
 public:
  explicit SpanToBeginTransform(bool collapse) noexcept : collapse_(collapse) {}

  std::optional<Reference> apply(const Reference& ref) const override { return ref; }
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view /*end*/) const override {
    return Ref3DSheetSpan{begin, begin, collapse_};
  }

 private:
  bool collapse_;
};

// Maps every 3-D span onto one fixed sheet and collapses it.
class CollapseOntoTransform final : public RefTransform {
 public:
  explicit CollapseOntoTransform(std::string_view sheet) noexcept : sheet_(sheet) {}

  std::optional<Reference> apply(const Reference& ref) const override { return ref; }
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view /*begin*/, std::string_view /*end*/) const override {
    return Ref3DSheetSpan{sheet_, sheet_, true};
  }

 private:
  std::string_view sheet_;
};

std::string ShiftFormula(std::string_view src, const RefTransform& transform) {
  Arena arena;
  const AstNode* root = ParseOrNull(src, arena);
  if (root == nullptr) {
    return "<parse-failed>";
  }
  const AstNode* shifted = shift_refs(*root, arena, transform);
  if (shifted == nullptr) {
    return "<arena-fail>";
  }
  return format_formula(*shifted);
}

class SelectiveColumnTransform final : public RefTransform {
 public:
  SelectiveColumnTransform(std::uint32_t target_col, std::uint32_t replacement_col, int* calls) noexcept
      : target_col_(target_col), replacement_col_(replacement_col), calls_(calls) {}

  std::optional<Reference> apply(const Reference& ref) const override {
    ++*calls_;
    if (ref.col != target_col_) {
      return ref;
    }
    Reference out = ref;
    out.col = replacement_col_;
    return out;
  }

 private:
  std::uint32_t target_col_;
  std::uint32_t replacement_col_;
  int* calls_;
};

class SheetTransform final : public RefTransform {
 public:
  explicit SheetTransform(std::string_view sheet) noexcept : sheet_(sheet) {}

  std::optional<Reference> apply(const Reference& ref) const override {
    Reference out = ref;
    out.sheet = sheet_;
    return out;
  }

 private:
  std::string_view sheet_;
};

std::string ParseShiftRelativeDump(std::string_view src, std::int32_t row_delta, std::int32_t col_delta) {
  Arena arena;
  const AstNode* root = ParseOrNull(src, arena);
  if (root == nullptr) {
    return "<parse-failed>";
  }
  const AstNode* shifted = shift_relative_refs(*root, arena, row_delta, col_delta);
  if (shifted == nullptr) {
    return "<arena-fail>";
  }
  return dump_sexpr(*shifted);
}

std::string ParseRowColShiftFormula(std::string_view src, RowColAxis axis, RowColEdit edit, std::uint32_t index,
                                    std::uint32_t count, std::string_view target_sheet = "Sheet1",
                                    bool local_means_target = true) {
  Arena arena;
  const AstNode* root = ParseOrNull(src, arena);
  if (root == nullptr) {
    return "<parse-failed>";
  }
  RowColShiftTransform transform(target_sheet, axis, edit, index, count, local_means_target);
  const AstNode* shifted = shift_refs(*root, arena, transform);
  if (shifted == nullptr) {
    return "<arena-fail>";
  }
  return format_formula(*shifted);
}

std::string ParseSheetRemovalFormula(std::string_view src, const std::vector<std::string_view>& order,
                                     std::uint32_t removed_index) {
  Arena arena;
  const AstNode* root = ParseOrNull(src, arena);
  if (root == nullptr) {
    return "<parse-failed>";
  }
  SheetRemovalTransform transform(order, removed_index);
  const AstNode* shifted = shift_refs(*root, arena, transform);
  if (shifted == nullptr) {
    return "<arena-fail>";
  }
  return format_formula(*shifted);
}

// ---------------------------------------------------------------------------
// shift_relative_refs (legacy wrapper)
// ---------------------------------------------------------------------------

TEST(ShiftRelativeRefs, IdentityZeroDelta) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1", 0, 0), "(ref A1)");
}

TEST(ShiftRelativeRefs, RejectsAstDeeperThanSharedLimit) {
  Arena arena;
  const AstNode* root = MakeTooDeepAst(arena);
  ASSERT_NE(root, nullptr);
  const AstNode* shifted = shift_relative_refs(*root, arena, 0, 0);
  ASSERT_NE(shifted, nullptr);
  ASSERT_EQ(shifted->kind(), NodeKind::ErrorLiteral);
  EXPECT_EQ(shifted->as_error_literal(), ErrorCode::Ref);
}

TEST(ShiftRelativeRefs, DepthCheckPreservesLargerCallerLimit) {
  Arena arena;
  const AstNode* root = MakeTooDeepAst(arena);
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(ast_depth_within_limit(*root, kMaxFormulaAstDepth + 1));
}

TEST(ShiftRelativeRefs, RowDeltaShiftsRelativeRow) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1", 2, 0), "(ref A3)");
}

TEST(ShiftRelativeRefs, ColDeltaShiftsRelativeCol) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1", 0, 2), "(ref C1)");
}

TEST(ShiftRelativeRefs, WrittenOutSpillAnchorShifts) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1#", 2, 0), "(spill-ref A3#)");
}

TEST(ShiftRelativeRefs, ComputedSpillAnchorShiftsInsideTheExpression) {
  // The operator itself has no reference to move; the shift lands on the
  // refs the anchor expression reads.
  EXPECT_EQ(ParseShiftRelativeDump("=OFFSET(A1,1,0)#", 2, 0), "(spill-ref (call OFFSET (ref A3) (num 1) (num 0))#)");
}

TEST(ShiftRelativeRefs, AbsoluteRowKept) {
  EXPECT_EQ(ParseShiftRelativeDump("=A$1", 5, 0), "(ref A$1)");
}

TEST(ShiftRelativeRefs, AbsoluteColKept) {
  EXPECT_EQ(ParseShiftRelativeDump("=$A1", 0, 5), "(ref $A1)");
}

TEST(ShiftRelativeRefs, BothAbsoluteUnchanged) {
  EXPECT_EQ(ParseShiftRelativeDump("=$A$1", 5, 5), "(ref $A$1)");
}

TEST(ShiftRelativeRefs, OutOfBoundsCollapsesToRef) {
  // A1 with row_delta=-1 produces row=-1 → out of bounds → #REF!.
  EXPECT_EQ(ParseShiftRelativeDump("=A1", -1, 0), "(err-lit #REF!)");
}

TEST(ShiftRelativeRefs, OutOfBoundsColumnCollapsesToRef) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1", 0, -1), "(err-lit #REF!)");
}

TEST(ShiftRelativeRefs, ShiftsBinaryOperands) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1+B2", 1, 1), "(binary + (ref B2) (ref C3))");
}

TEST(ShiftRelativeRefs, RangeOpShiftsBothEndpoints) {
  EXPECT_EQ(ParseShiftRelativeDump("=A1:B2", 1, 1), "(range (ref B2) (ref C3))");
}

TEST(ShiftRelativeRefs, FullColumnUnchangedByRowDelta) {
  EXPECT_EQ(ParseShiftRelativeDump("=A:A", 5, 0), "(ref A:A)");
}

TEST(ShiftRelativeRefs, FullColumnShiftedByColDelta) {
  EXPECT_EQ(ParseShiftRelativeDump("=A:A", 0, 1), "(ref B:B)");
}

TEST(ShiftRelativeRefs, FullRowShiftedByRowDelta) {
  EXPECT_EQ(ParseShiftRelativeDump("=1:1", 1, 0), "(ref 2:2)");
}

TEST(ShiftRelativeRefs, NameRefUntouched) {
  EXPECT_EQ(ParseShiftRelativeDump("=foo", 1, 1), "(name foo)");
}

TEST(ShiftRelativeRefs, IdentityWalkPreservesPointer) {
  Arena arena;
  const AstNode* root = ParseOrNull("=$A$1+$B$2", arena);
  ASSERT_NE(root, nullptr);
  const AstNode* shifted = shift_relative_refs(*root, arena, 5, 5);
  EXPECT_EQ(shifted, root) << "absolute-only refs should round-trip without allocation";
}

// Respells the unqualified name and the call `x` to `X`.
class RespellXTransform final : public RefTransform {
 public:
  std::optional<Reference> apply(const Reference& ref) const override { return ref; }
  std::optional<NameRespell> apply_name(std::string_view sheet, std::string_view name) const override {
    if (!sheet.empty() || name != "x") {
      return std::nullopt;
    }
    return NameRespell{"X"};
  }
  std::optional<std::string_view> apply_call_name(std::string_view name) const override {
    if (name != "x") {
      return std::nullopt;
    }
    return std::string_view("X");
  }
};

// A LET binding sees only the names bound before it, a LET body and a LAMBDA body all of theirs.
TEST(ShiftRefs, NameHooksSkipLetAndLambdaBindings) {
  const RespellXTransform transform;
  EXPECT_EQ(rewrite_formula("=x+x(1)", transform).text, "=X+X(1)");
  EXPECT_FALSE(rewrite_formula("=LET(x,1,x+x(1))", transform).changed);
  EXPECT_EQ(rewrite_formula("=LET(a,x,x,2,a+x)", transform).text, "=LET(a,X,x,2,a+x)");
  EXPECT_EQ(rewrite_formula("=LAMBDA(x,x+1)(x)", transform).text, "=LAMBDA(x,x+1)(X)");
  EXPECT_EQ(rewrite_formula("=LET(f,LAMBDA(x,x),f(x))", transform).text, "=LET(f,LAMBDA(x,x),f(X))");
}

TEST(ShiftRefs, IdentityWalkDoesNotAllocateVariadicChildren) {
  IdentityTransform transform;

  {
    Arena arena;
    AstNode* first = make_literal(arena, Value::number(1.0));
    AstNode* second = make_literal(arena, Value::number(2.0));
    const AstNode* args[] = {first, second};
    AstNode* call = make_call(arena, "SUM", args, 2);
    ASSERT_NE(call, nullptr);
    const std::size_t before = arena.bytes_used();
    EXPECT_EQ(shift_refs(*call, arena, transform), call);
    EXPECT_EQ(arena.bytes_used(), before);
  }
  {
    Arena arena;
    AstNode* first = make_literal(arena, Value::number(1.0));
    AstNode* second = make_literal(arena, Value::number(2.0));
    const AstNode* children[] = {first, second};
    AstNode* union_node = make_union_op(arena, children, 2);
    ASSERT_NE(union_node, nullptr);
    const std::size_t before = arena.bytes_used();
    EXPECT_EQ(shift_refs(*union_node, arena, transform), union_node);
    EXPECT_EQ(arena.bytes_used(), before);
  }
  {
    Arena arena;
    AstNode* first = make_literal(arena, Value::number(1.0));
    AstNode* second = make_literal(arena, Value::number(2.0));
    const AstNode* elements[] = {first, second};
    AstNode* array = make_array_literal(arena, 1, 2, elements);
    ASSERT_NE(array, nullptr);
    const std::size_t before = arena.bytes_used();
    EXPECT_EQ(shift_refs(*array, arena, transform), array);
    EXPECT_EQ(arena.bytes_used(), before);
  }
  {
    Arena arena;
    AstNode* binding_expr = make_literal(arena, Value::number(1.0));
    AstNode* body = make_literal(arena, Value::number(2.0));
    const std::string_view names[] = {"x"};
    const AstNode* exprs[] = {binding_expr};
    AstNode* let_node = make_let_binding(arena, names, exprs, 1, body);
    ASSERT_NE(let_node, nullptr);
    const std::size_t before = arena.bytes_used();
    EXPECT_EQ(shift_refs(*let_node, arena, transform), let_node);
    EXPECT_EQ(arena.bytes_used(), before);
  }
  {
    Arena arena;
    AstNode* callee = make_name_ref(arena, "fn");
    AstNode* arg = make_literal(arena, Value::number(1.0));
    const AstNode* args[] = {arg};
    AstNode* lambda_call = make_lambda_call(arena, callee, args, 1);
    ASSERT_NE(lambda_call, nullptr);
    const std::size_t before = arena.bytes_used();
    EXPECT_EQ(shift_refs(*lambda_call, arena, transform), lambda_call);
    EXPECT_EQ(arena.bytes_used(), before);
  }
}

TEST(ShiftRefs, ChangedMiddleChildPreservesPrefixAndAppliesOnce) {
  Arena arena;
  AstNode* first = make_ref(arena, Reference{});
  Reference middle_ref;
  middle_ref.col = 1;
  AstNode* middle = make_ref(arena, middle_ref);
  Reference last_ref;
  last_ref.col = 2;
  AstNode* last = make_ref(arena, last_ref);
  const AstNode* args[] = {first, middle, last};
  AstNode* call = make_call(arena, "SUM", args, 3);
  ASSERT_NE(call, nullptr);

  int calls = 0;
  SelectiveColumnTransform transform(1, 9, &calls);
  const AstNode* shifted = shift_refs(*call, arena, transform);
  ASSERT_NE(shifted, nullptr);
  ASSERT_EQ(shifted->kind(), NodeKind::Call);
  EXPECT_EQ(calls, 3);
  EXPECT_EQ(&shifted->as_call_arg(0), first);
  EXPECT_NE(&shifted->as_call_arg(1), middle);
  EXPECT_EQ(shifted->as_call_arg(1).as_ref().col, 9u);
  EXPECT_EQ(&shifted->as_call_arg(2), last);
}

TEST(ShiftRefs, PropagatesInternFailureFromChangedReference) {
  Arena source_arena;
  Reference source_ref;
  source_ref.sheet = "Sheet1";
  AstNode* root = make_ref(source_arena, source_ref);
  ASSERT_NE(root, nullptr);

  const std::string long_sheet(512, 'x');
  Arena destination_arena(256, 256);
  SheetTransform transform(long_sheet);
  EXPECT_EQ(shift_refs(*root, destination_arena, transform), nullptr);
}

TEST(ShiftRefs, LetBodyOnlyChangePreservesBindingExpression) {
  Arena arena;
  AstNode* binding_expr = make_literal(arena, Value::number(1.0));
  Reference body_ref;
  body_ref.col = 1;
  AstNode* body = make_ref(arena, body_ref);
  const std::string_view names[] = {"x"};
  const AstNode* exprs[] = {binding_expr};
  AstNode* let_node = make_let_binding(arena, names, exprs, 1, body);
  ASSERT_NE(let_node, nullptr);

  int calls = 0;
  SelectiveColumnTransform transform(1, 9, &calls);
  const AstNode* shifted = shift_refs(*let_node, arena, transform);
  ASSERT_NE(shifted, nullptr);
  ASSERT_EQ(shifted->kind(), NodeKind::LetBinding);
  EXPECT_EQ(calls, 1);
  EXPECT_EQ(&shifted->as_let_binding_expr(0), binding_expr);
  EXPECT_NE(&shifted->as_let_body(), body);
  EXPECT_EQ(shifted->as_let_body().as_ref().col, 9u);
}

TEST(ShiftRefs, LambdaCalleeChangePreservesArguments) {
  Arena arena;
  Reference callee_ref;
  callee_ref.col = 1;
  AstNode* callee = make_ref(arena, callee_ref);
  Reference arg_ref;
  arg_ref.col = 0;
  AstNode* arg = make_ref(arena, arg_ref);
  const AstNode* args[] = {arg};
  AstNode* lambda_call = make_lambda_call(arena, callee, args, 1);
  ASSERT_NE(lambda_call, nullptr);

  int calls = 0;
  SelectiveColumnTransform transform(1, 9, &calls);
  const AstNode* shifted = shift_refs(*lambda_call, arena, transform);
  ASSERT_NE(shifted, nullptr);
  ASSERT_EQ(shifted->kind(), NodeKind::LambdaCall);
  EXPECT_EQ(calls, 2);
  EXPECT_NE(&shifted->as_lambda_call_callee(), callee);
  EXPECT_EQ(shifted->as_lambda_call_callee().as_ref().col, 9u);
  EXPECT_EQ(&shifted->as_lambda_call_arg(0), arg);
}

// ---------------------------------------------------------------------------
// Range-level row/column transforms
// ---------------------------------------------------------------------------

TEST(ShiftRefsWithRowCol, RowDeleteShrinksFirstEndpoint) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1), "SUM(A1:A2)");
}

TEST(ShiftRefsWithRowCol, RowDeleteShrinksLastEndpoint) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 2, 1), "SUM(A1:A2)");
}

TEST(ShiftRefsWithRowCol, RowDeleteShrinksMiddleAndPreservesAbsoluteFlags) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM($A$1:$A$5)", RowColAxis::kRow, RowColEdit::kDelete, 1, 2), "SUM($A$1:$A$3)");
}

TEST(ShiftRefsWithRowCol, RowDeleteCollapsesSingletonReference) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A2:A2)", RowColAxis::kRow, RowColEdit::kDelete, 1, 1), "SUM(#REF!)");
}

TEST(ShiftRefsSpillCollapse, RowDeleteKeepsTheHashWithQualifier) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet3!D5#)", RowColAxis::kRow, RowColEdit::kDelete, 4, 1, "Sheet3", false),
            "SUM(Sheet3!#REF!#)");
}

TEST(ShiftRefsSpillCollapse, RowDeleteKeepsTheHashWithoutQualifier) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(D5#)", RowColAxis::kRow, RowColEdit::kDelete, 4, 1, "Sheet3", true),
            "SUM(#REF!#)");
}

TEST(ShiftRefsSpillCollapse, SheetRemovalKeepsTheHashAndAddress) {
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet3!D5#)", {"Sheet1", "Sheet3"}, 1U), "SUM(#REF!D5#)");
}

TEST(ShiftRefsWithRowCol, RowDeleteCollapsesFullyDeletedMultiCellRange) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A2:A4)", RowColAxis::kRow, RowColEdit::kDelete, 1, 3), "SUM(#REF!)");
}

TEST(ShiftRefsWithRowCol, ColDeleteShrinksRange) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A1:D1)", RowColAxis::kCol, RowColEdit::kDelete, 1, 1), "SUM(A1:C1)");
}

TEST(ShiftRefsWithRowCol, WholeRowAndColumnRangesShrink) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(1:4)", RowColAxis::kRow, RowColEdit::kDelete, 1, 1), "SUM(1:3)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A:D)", RowColAxis::kCol, RowColEdit::kDelete, 1, 1), "SUM(A:C)");
}

TEST(ShiftRefsWithRowCol, QualifiedRangeInheritsSheetForBothEndpoints) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1!A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1, "Sheet1", false),
            "SUM(Sheet1!A1:A2)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet2!A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1, "Sheet1", false),
            "SUM(Sheet2!A1:A3)");
}

TEST(ShiftRefsWithRowCol, StructuralEditsPreserveThreeDCoordinates) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1:Sheet2!A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1, "", true),
            "SUM(Sheet1:Sheet2!A1:A3)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1:Sheet2!A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1, "", true),
            "SUM(Sheet1:Sheet2!A3)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1:Sheet2!A1:C1)", RowColAxis::kCol, RowColEdit::kDelete, 0, 1, "", true),
            "SUM(Sheet1:Sheet2!A1:C1)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1:Sheet2!A1:A3)", RowColAxis::kRow, RowColEdit::kInsert, 0, 1, "", true),
            "SUM(Sheet1:Sheet2!A1:A3)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1:Sheet2!A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1, "Sheet1",
                                    false),
            "SUM(Sheet1:Sheet2!A1:A3)");
}

TEST(ShiftRefsWithRowCol, CrossSheetQualifiedRangesOnlyRewriteTargetSheet) {
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(Sheet1!A1:A3)+SUM(Sheet2!A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 1,
                                    "Sheet1", false),
            "SUM(Sheet1!A1:A2)+SUM(Sheet2!A1:A3)");
}

// Every operand of a qualified `:` chain reads the qualified sheet, the
// width-1 and later area tokens included, so only an edit there moves them.
TEST(ShiftRefsWithRowCol, QualifiedChainMovesEveryOperandOnTheQualifiedSheet) {
  EXPECT_EQ(
      ParseRowColShiftFormula("=SUM(Sheet2!A1:C3:E5)", RowColAxis::kRow, RowColEdit::kInsert, 0, 1, "Sheet2", false),
      "SUM(Sheet2!A2:C4:E6)");
  EXPECT_EQ(
      ParseRowColShiftFormula("=SUM(Sheet2!A1:C3:E5)", RowColAxis::kRow, RowColEdit::kInsert, 0, 1, "Sheet1", true),
      "SUM(Sheet2!A1:C3:E5)");
  EXPECT_EQ(
      ParseRowColShiftFormula("=SUM(Sheet2!A1:B2:C3:D4)", RowColAxis::kRow, RowColEdit::kInsert, 0, 1, "Sheet2", false),
      "SUM(Sheet2!A2:B3:C4:D5)");
  EXPECT_EQ(
      ParseRowColShiftFormula("=SUM(Sheet2!A1:B2:C3:D4)", RowColAxis::kRow, RowColEdit::kInsert, 0, 1, "Sheet1", true),
      "SUM(Sheet2!A1:B2:C3:D4)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM('シート 2'!A1:C3:E5)", RowColAxis::kCol, RowColEdit::kInsert, 0, 1,
                                    "シート 2", false),
            "SUM('シート 2'!B1:D3:F5)");
}

TEST(ShiftRefsWithSheetRename, QualifiedChainKeepsLaterOperandsBare) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Sheet2!A1:C3:E5)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet2", "データ");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM(データ!A1:C3:E5)");
}

// A whole-axis token that a delete narrows to one column or row becomes the
// single Ref its own text parses to.
TEST(ShiftRefsWithRowCol, WholeAxisTokenNarrowedToOneAxisIsTheSingleRef) {
  const struct {
    const char* src;
    RowColAxis axis;
    std::uint32_t index;
    std::string_view target;
    bool local;
    const char* want;
  } kCases[] = {
      {"=SUM(A:B)", RowColAxis::kCol, 1, "Sheet1", true, "SUM(A:A)"},
      {"=SUM($A:$B)", RowColAxis::kCol, 1, "Sheet1", true, "SUM($A:$A)"},
      {"=SUM(Sheet1!A:B)", RowColAxis::kCol, 1, "Sheet1", false, "SUM(Sheet1!A:A)"},
      {"=SUM(1:2)", RowColAxis::kRow, 1, "Sheet1", true, "SUM(1:1)"},
      {"=SUM(A:B:D:D)", RowColAxis::kCol, 1, "Sheet1", true, "SUM(A:A:C:C)"},
      {"=SUM(B:C)*2", RowColAxis::kCol, 2, "Sheet1", true, "SUM(B:B)*2"},
  };
  for (const auto& c : kCases) {
    Arena arena;
    const AstNode* root = ParseOrNull(c.src, arena);
    ASSERT_NE(root, nullptr) << c.src;
    RowColShiftTransform transform(c.target, c.axis, RowColEdit::kDelete, c.index, 1, c.local);
    const AstNode* shifted = shift_refs(*root, arena, transform);
    ASSERT_NE(shifted, nullptr) << c.src;
    const std::string text = format_formula(*shifted);
    EXPECT_EQ(text, c.want) << c.src;
    Arena reparsed_arena;
    const AstNode* reparsed = ParseOrNull(text, reparsed_arena);
    ASSERT_NE(reparsed, nullptr) << text;
    EXPECT_EQ(dump_sexpr(*shifted), dump_sexpr(*reparsed)) << c.src;
  }
}

// A mixed-anchor whole-axis token moves each endpoint by its own flag.
TEST(ShiftRelativeRefs, MixedAnchorWholeAxisTokenWidens) {
  EXPECT_EQ(ParseShiftRelativeDump("=SUM($A:A)", 1, 1), "(call SUM (range (ref $A:$A) spliced (ref B:B)))");
  EXPECT_EQ(ParseShiftRelativeDump("=SUM(A:$A)", 1, 1), "(call SUM (range (ref B:B) spliced (ref $A:$A)))");
  EXPECT_EQ(ParseShiftRelativeDump("=SUM($1:1)", 1, 1), "(call SUM (range (ref $1:$1) spliced (ref 2:2)))");
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM($A:A)", arena);
  ASSERT_NE(root, nullptr);
  const AstNode* shifted = shift_relative_refs(*root, arena, 1, 1);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM($A:B)");
}

// ---------------------------------------------------------------------------
// shift_refs with SheetRenameTransform
// ---------------------------------------------------------------------------

TEST(ShiftRefsWithSheetRename, RenamesQualifiedRefs) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1!A1+Sheet1!$B$2", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "Renamed!A1+Renamed!$B$2");
}

TEST(ShiftRefsWithSheetRename, RenamesSheetQualifiedNames) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1!Rate+Other!Rate+Rate", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("sheet1", "My Sheet");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "'My Sheet'!Rate+Other!Rate+Rate");
}

TEST(ShiftRefsWithSheetRename, RenamesSheetQualifiedNameCalls) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1!Fn(Sheet1!A1)+Fn(1)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "My Sheet");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "'My Sheet'!Fn('My Sheet'!A1)+Fn(1)");
}

TEST(ShiftRefsWithSheetRemoval, SheetQualifiedNameOnRemovedSheetBecomesRef) {
  EXPECT_EQ(ParseSheetRemovalFormula("=Sheet2!Rate+Sheet1!Rate+Rate", {"Sheet1", "Sheet2"}, 1U),
            "#REF!+Sheet1!Rate+Rate");
}

// The whole call collapses: `#REF!(3)` would not parse back.
TEST(ShiftRefsWithSheetRemoval, SheetQualifiedNameCallOnRemovedSheetBecomesRef) {
  EXPECT_EQ(ParseSheetRemovalFormula("=Sheet2!Fn(3)+Sheet1!Fn(A1)", {"Sheet1", "Sheet2"}, 1U), "#REF!+Sheet1!Fn(A1)");
}

// A callee rebound to the workbook-scoped name keeps the call; a dropped one still collapses.
TEST(ShiftRefsWithSheetRemoval, ReboundLambdaCallCalleeKeepsTheCall) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet2!Fn(3)+Sheet2!Gn(4)", arena);
  ASSERT_NE(root, nullptr);
  const std::vector<std::string_view> order{"Sheet1", "Sheet2"};
  SheetRemovalTransform transform(order, 1U, {"Fn"});
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "[0]!Fn(3)+#REF!");
}

TEST(ShiftRefsWithRowColShift, SheetQualifiedNameIsUntouched) {
  EXPECT_EQ(ParseRowColShiftFormula("=Sheet1!Rate+A2", RowColAxis::kRow, RowColEdit::kInsert, 0U, 1U),
            "Sheet1!Rate+A3");
}

TEST(ShiftRefsWithRowColShift, OtherBookCallShiftsItsArgumentsOnly) {
  EXPECT_EQ(ParseRowColShiftFormula("='/p/a.xla'!f(A1,2)", RowColAxis::kRow, RowColEdit::kInsert, 0U, 1U),
            "'/p/a.xla'!f(A2,2)");
}

TEST(ShiftRefsWithSheetRename, RenameMatchIsCaseInsensitive) {
  Arena arena;
  const AstNode* root = ParseOrNull("=sheet1!A1", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "Renamed!A1");
}

TEST(ShiftRefsWithSheetRename, QuotedSourceSheetRenamesToBareTarget) {
  Arena arena;
  const AstNode* root = ParseOrNull("='Sheet 1'!A1", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet 1", "Sheet1");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "Sheet1!A1");
}

TEST(ShiftRefsWithSheetRename, BareSourceSheetRenamesToQuotedTarget) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1!A1", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "New Sheet");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "'New Sheet'!A1");
}

TEST(ShiftRefsWithSheetRename, NonMatchingSheetIsUnchanged) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet2!A1", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  EXPECT_EQ(shifted, root) << "unrelated sheet should not allocate";
}

TEST(ShiftRefsWithSheetRename, LocalRefsUnchanged) {
  Arena arena;
  const AstNode* root = ParseOrNull("=A1+B2", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  EXPECT_EQ(shifted, root) << "local references should not allocate";
}

TEST(ShiftRefsWithSheetRename, RangeWithSheetRenamed) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1!A1:Sheet1!B2", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "Renamed!A1:Renamed!B2");
}

TEST(ShiftRefsWithSheetRename, RenamesBoth3DSpanEndpoints) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Sheet1:Sheet2!A1:B2)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet1", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM(Renamed:Sheet2!A1:B2)");
}

TEST(ShiftRefsWithSheetRename, RenamesEitherBare3DSpanEndpoint) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Sheet1:Sheet2!A1)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Sheet2", "Renamed");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM(Sheet1:Renamed!A1)");
}

TEST(ShiftRefsWithSheetRename, RenamesEitherQuoted3DSpanEndpoint) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM('Data:S2'!A1)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("S2", "Summary");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM(Data:Summary!A1)");
}

TEST(ShiftRefsWithSheetRename, Quoted3DSpanUsesQuotedRenamedEndpoint) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM('Data:S2'!A1)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("S2", "New Sheet");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM('Data:New Sheet'!A1)");
}

TEST(ShiftRefsWithSheetRename, Quoted3DSpanRenamesBeginEndpoint) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM('S1:Data'!A1)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("S1", "New Sheet");
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM('New Sheet:Data'!A1)");
}

TEST(ShiftRefsWithSheetRename, Unrelated3DSpanPreservesIdentity) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Sheet1:Sheet2!A1)", arena);
  ASSERT_NE(root, nullptr);
  SheetRenameTransform transform("Other", "Renamed");
  EXPECT_EQ(shift_refs(*root, arena, transform), root);
}

TEST(ShiftRefs, RelativeShiftUpdates3DRangeTail) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1:Sheet2!A1:B2", arena);
  ASSERT_NE(root, nullptr);
  const AstNode* shifted = shift_relative_refs(*root, arena, 2, 3);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "Sheet1:Sheet2!D3:E4");
}

TEST(AstShiftRef3DCollapse, UncollapsedEqualSpanKeepsThreeDSpelling) {
  const SpanToBeginTransform transform(/*collapse=*/false);
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!A1)", transform), "SUM(Sheet1:Sheet1!A1)");
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!A1:B2)", transform), "SUM(Sheet1:Sheet1!A1:B2)");
}

TEST(AstShiftRef3DCollapse, UncollapsedIdentitySpanPreservesPointer) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Sheet1:Sheet1!A1)", arena);
  ASSERT_NE(root, nullptr);
  const SpanToBeginTransform transform(/*collapse=*/false);
  EXPECT_EQ(shift_refs(*root, arena, transform), root);
}

TEST(AstShiftRef3DCollapse, CollapsedSpanBecomesSingleSheetReference) {
  const SpanToBeginTransform transform(/*collapse=*/true);
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!A1)", transform), "SUM(Sheet1!A1)");
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!$A$1:B2)", transform), "SUM(Sheet1!$A$1:B2)");
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!A:C)", transform), "SUM(Sheet1!A:C)");
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!B:B)", transform), "SUM(Sheet1!B:B)");
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!2:4)", transform), "SUM(Sheet1!2:4)");
}

TEST(AstShiftRef3DCollapse, CollapsedSpanOnUnchangedEqualSpanStillCollapses) {
  const SpanToBeginTransform transform(/*collapse=*/true);
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet1!A1)", transform), "SUM(Sheet1!A1)");
}

TEST(AstShiftRef3DCollapse, CollapsedSpanRecomputesQuoting) {
  EXPECT_EQ(ShiftFormula("=SUM(Sheet1:Sheet3!A1)", CollapseOntoTransform("My Sheet")), "SUM('My Sheet'!A1)");
  EXPECT_EQ(ShiftFormula("=SUM('A b:C d'!A1:B2)", CollapseOntoTransform("Plain")), "SUM(Plain!A1:B2)");
}

TEST(AstShiftRef3DCollapse, CollapsedSpanReparsesAsOrdinaryReference) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet1:Sheet3!A1:B2", arena);
  ASSERT_NE(root, nullptr);
  const SpanToBeginTransform transform(/*collapse=*/true);
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  const std::string text = format_formula(*shifted);
  const AstNode* reparsed = ParseOrNull(text, arena);
  ASSERT_NE(reparsed, nullptr);
  EXPECT_EQ(dump_sexpr(*shifted), dump_sexpr(*reparsed));
}

// ---------------------------------------------------------------------------
// shift_refs with SheetRemovalTransform
// ---------------------------------------------------------------------------

TEST(ShiftRefsWithSheetRemoval, RemovesNormalQualifiedReference) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  EXPECT_EQ(ParseSheetRemovalFormula("=Sheet2!A1", order, /*removed_index=*/1), "#REF!A1");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet2!A1:B2)+1", order, /*removed_index=*/1), "SUM(#REF!A1:B2)+1");
  EXPECT_EQ(ParseSheetRemovalFormula("=Sheet1!A1", order, /*removed_index=*/1), "Sheet1!A1");
  EXPECT_EQ(ParseSheetRemovalFormula("=A1", order, /*removed_index=*/1), "A1");
}

TEST(ShiftRefsWithSheetRemoval, MiddleSpanKeepsEndpoints) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet1:Sheet3!A1)", order, /*removed_index=*/1), "SUM(Sheet1:Sheet3!A1)");
}

TEST(ShiftRefsWithSheetRemoval, MiddleSpanPreservesIdentity) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Sheet1:Sheet3!A1)", arena);
  ASSERT_NE(root, nullptr);
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  SheetRemovalTransform transform(order, /*removed_index=*/1);
  EXPECT_EQ(shift_refs(*root, arena, transform), root);
}

TEST(ShiftRefsWithSheetRemoval, BeginAndEndSpansMoveInward) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet1:Sheet3!A1)", order, /*removed_index=*/0), "SUM(Sheet2:Sheet3!A1)");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet1:Sheet3!A1)", order, /*removed_index=*/2), "SUM(Sheet1:Sheet2!A1)");
}

TEST(ShiftRefsWithSheetRemoval, ReverseSpanMovesInward) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet3:Sheet1!A1)", order, /*removed_index=*/2), "SUM(Sheet2:Sheet1!A1)");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet3:Sheet1!A1)", order, /*removed_index=*/0), "SUM(Sheet3:Sheet2!A1)");
}

TEST(ShiftRefsWithSheetRemoval, DegenerateAndUnresolvedSpansCollapse) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet2:Sheet2!A1)", order, /*removed_index=*/1), "SUM(#REF!A1)");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Missing:Sheet3!A1)", order, /*removed_index=*/1), "SUM(Missing:Sheet3!A1)");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet2:Missing!A1)", order, /*removed_index=*/1), "SUM(#REF!A1)");
}

TEST(ShiftRefsWithSheetRemoval, UnresolvedSpanOutsideRemovalPreservesAstIdentity) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Missing:Sheet3!A1)", arena);
  ASSERT_NE(root, nullptr);
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  SheetRemovalTransform transform(order, /*removed_index=*/1);
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(shifted, root);
  EXPECT_EQ(format_formula(*shifted), "SUM(Missing:Sheet3!A1)");
}

TEST(ShiftRefsWithSheetRemoval, StringLiteralIsUntouched) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2"};
  Arena arena;
  const AstNode* literal = ParseOrNull("=\"Sheet2!A1\"", arena);
  ASSERT_NE(literal, nullptr);
  SheetRemovalTransform transform(order, /*removed_index=*/1);
  EXPECT_EQ(shift_refs(*literal, arena, transform), literal);
}

// ---------------------------------------------------------------------------
// Direct RefTransform usage with a custom subclass
// ---------------------------------------------------------------------------

namespace {

// Test fixture transform: rewrites every Reference's column to 5
// regardless of input. Demonstrates that a one-line custom RefTransform
// integrates cleanly.
class FixedColTransform final : public RefTransform {
 public:
  std::optional<Reference> apply(const Reference& ref) const override {
    Reference out = ref;
    out.col = 5;
    return out;
  }
};

// Test fixture transform: table `Gone` was dropped and column `Dropped` was
// deleted from every table; `Old` was renamed to `New`.
class TableEditTransform final : public RefTransform {
 public:
  std::optional<Reference> apply(const Reference& ref) const override { return ref; }

  std::optional<StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                          std::string_view column) const override {
    if (table == "Gone" || column.find("Dropped") != std::string_view::npos) {
      return std::nullopt;
    }
    return StructuredRefTarget{table == "Old" ? std::string_view("New") : table, {}};
  }
};

std::string ParseTableEditFormula(std::string_view src) {
  Arena arena;
  const AstNode* root = ParseOrNull(src, arena);
  if (root == nullptr) {
    return "<parse-failed>";
  }
  TableEditTransform transform;
  const AstNode* shifted = shift_refs(*root, arena, transform);
  if (shifted == nullptr) {
    return "<arena-fail>";
  }
  return format_formula(*shifted);
}

}  // namespace

// A structured reference whose table or column is gone collapses to `#REF!`
// like a deleted cell.
TEST(ShiftRefsCustom, StructuredRefToRemovedTargetBecomesRef) {
  EXPECT_EQ(ParseTableEditFormula("=SUM(Gone[Amount])"), "SUM(#REF!)");
  EXPECT_EQ(ParseTableEditFormula("=SUM(Keep[Dropped])+1"), "SUM(#REF!)+1");
  EXPECT_EQ(ParseTableEditFormula("=SUM(Keep[[#Data],[Dropped]])"), "SUM(#REF!)");
  EXPECT_EQ(ParseTableEditFormula("=SUM(Keep[Amount],Old[売上])"), "SUM(Keep[Amount],New[売上])");
  EXPECT_EQ(ParseTableEditFormula("=Keep[@Dropped]*2"), "#REF!*2");
}

TEST(ShiftRefsCustom, UntouchedStructuredRefKeepsIdentity) {
  Arena arena;
  const AstNode* root = ParseOrNull("=SUM(Keep[Amount])+Keep[@Amount]", arena);
  ASSERT_NE(root, nullptr);
  TableEditTransform transform;
  EXPECT_EQ(shift_refs(*root, arena, transform), root);
}

TEST(ShiftRefsCustom, FixedColTransformRewritesEveryRef) {
  Arena arena;
  const AstNode* root = ParseOrNull("=A1+B2", arena);
  ASSERT_NE(root, nullptr);
  FixedColTransform transform;
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(dump_sexpr(*shifted), "(binary + (ref F1) (ref F2))");
}

TEST(ShiftRefsCustom, DefaultRangeHookTransformsBothEndpoints) {
  Arena arena;
  const AstNode* root = ParseOrNull("=A1:B2", arena);
  ASSERT_NE(root, nullptr);
  FixedColTransform transform;
  const AstNode* shifted = shift_refs(*root, arena, transform);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "F1:F2");
}

// ---------------------------------------------------------------------------
// `#REF!` collapse sites
// ---------------------------------------------------------------------------

// A row or column deletion keeps the qualifier the reference was written
// with, on another sheet or its own; an unqualified one collapses bare.
TEST(ShiftRefsRefErrorSite, RowColDeleteKeepsTheWrittenQualifier) {
  const struct {
    const char* src;
    RowColAxis axis;
    std::uint32_t index;
    std::string_view target;
    bool local;
    const char* want;
  } kCases[] = {
      {"=Sheet3!A5", RowColAxis::kRow, 4, "Sheet3", false, "Sheet3!#REF!"},
      {"=Sheet3!A5", RowColAxis::kRow, 4, "Sheet3", true, "Sheet3!#REF!"},
      {"=Sheet3!$A$5*2", RowColAxis::kRow, 4, "Sheet3", false, "Sheet3!#REF!*2"},
      {"=SUM(Sheet3!A5:A5)", RowColAxis::kRow, 4, "Sheet3", false, "SUM(Sheet3!#REF!)"},
      {"='Data 1'!A1", RowColAxis::kRow, 0, "Data 1", false, "'Data 1'!#REF!"},
      {"='Q1'!A1", RowColAxis::kRow, 0, "Q1", false, "'Q1'!#REF!"},
      {"=A5", RowColAxis::kRow, 4, "Sheet3", true, "#REF!"},
      {"=Sheet3!B5", RowColAxis::kCol, 1, "Sheet3", false, "Sheet3!#REF!"},
      {"=SUM(Sheet3!B1:B3)", RowColAxis::kCol, 1, "Sheet3", false, "SUM(Sheet3!#REF!)"},
  };
  for (const auto& c : kCases) {
    EXPECT_EQ(ParseRowColShiftFormula(c.src, c.axis, RowColEdit::kDelete, c.index, 1, c.target, c.local), c.want)
        << c.src;
  }
}

// The qualifier a `:` chain lends its bare operands was never written there.
TEST(ShiftRefsRefErrorSite, LentChainQualifierIsNotKept) {
  EXPECT_EQ(
      ParseRowColShiftFormula("=SUM(Sheet3!A1:A3:B5:B5)", RowColAxis::kRow, RowColEdit::kDelete, 4, 1, "Sheet3", false),
      "SUM(#REF!)");
  EXPECT_EQ(ParseRowColShiftFormula("=SUM(A1:A3)", RowColAxis::kRow, RowColEdit::kDelete, 0, 3), "SUM(#REF!)");
}

// A sheet deletion keeps the address after `#REF!`, in the shape it was written.
TEST(ShiftRefsRefErrorSite, SheetRemovalKeepsTheAddress) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  const struct {
    const char* src;
    const char* want;
  } kCases[] = {
      {"=Sheet3!A1", "#REF!A1"},
      {"=Sheet3!$A$1", "#REF!$A$1"},
      {"='Sheet3'!A1*2", "#REF!A1*2"},
      {"=SUM(Sheet3!A1:A5)", "SUM(#REF!A1:A5)"},
      {"=SUM(Sheet3!A:A)", "SUM(#REF!A:A)"},
      {"=SUM(Sheet3!A:B)", "SUM(#REF!A:B)"},
      {"=SUM(Sheet3!$A:$B)", "SUM(#REF!$A:$B)"},
      {"=SUM(Sheet3!1:3)", "SUM(#REF!1:3)"},
      {"=SUM(Sheet3:Sheet3!A1)", "SUM(#REF!A1)"},
      {"=SUM(Sheet3:Sheet3!A1:B2)", "SUM(#REF!A1:B2)"},
      {"=SUM(Sheet3:Sheet3!A:B)", "SUM(#REF!A:B)"},
  };
  for (const auto& c : kCases) {
    EXPECT_EQ(ParseSheetRemovalFormula(c.src, order, /*removed_index=*/2), c.want) << c.src;
  }
}

// Removing one endpoint of a two-sheet span leaves a single-sheet reference.
TEST(ShiftRefsRefErrorSite, SpanShrunkToOneSheetIsASingleSheetReference) {
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2", "Sheet3"};
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet2:Sheet3!A1:B2)", order, /*removed_index=*/2), "SUM(Sheet2!A1:B2)");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet2:Sheet3!A1)", order, /*removed_index=*/1), "SUM(Sheet3!A1)");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Sheet3:Sheet2!A:B)", order, /*removed_index=*/2), "SUM(Sheet2!A:B)");
}

// An already collapsed `Sheet!#REF!` is left alone by an edit that does not
// touch its sheet, without a new node.
TEST(ShiftRefsRefErrorSite, UntouchedQualifiedSiteKeepsTheSamePointer) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet3!#REF!*2", arena);
  ASSERT_NE(root, nullptr);
  const std::vector<std::string_view> order = {"Sheet1", "Sheet3"};
  const RowColShiftTransform row_edit("Sheet3", RowColAxis::kRow, RowColEdit::kDelete, 0, 1);
  const SheetRenameTransform other_rename("Sheet1", "Renamed");
  const SheetRemovalTransform other_removal(order, /*removed_index=*/0);
  EXPECT_EQ(shift_refs(*root, arena, row_edit), root);
  EXPECT_EQ(shift_refs(*root, arena, other_rename), root);
  EXPECT_EQ(shift_refs(*root, arena, other_removal), root);
  EXPECT_EQ(shift_relative_refs(*root, arena, 3, 3), root);
}

// The qualifier follows a rename and outlives the transform's own string.
TEST(ShiftRefsRefErrorSite, QualifiedSiteFollowsARename) {
  Arena arena;
  const AstNode* root = ParseOrNull("=Sheet3!#REF!*2", arena);
  ASSERT_NE(root, nullptr);
  const AstNode* renamed = nullptr;
  const AstNode* quoted = nullptr;
  {
    const std::string new_name = "Ren";
    const SheetRenameTransform rename("Sheet3", new_name);
    renamed = shift_refs(*root, arena, rename);
    const std::string spaced = "My Sheet";
    const SheetRenameTransform rename_spaced("sheet3", spaced);
    quoted = shift_refs(*root, arena, rename_spaced);
  }
  ASSERT_NE(renamed, nullptr);
  ASSERT_NE(quoted, nullptr);
  EXPECT_NE(renamed, root);
  EXPECT_EQ(format_formula(*renamed), "Ren!#REF!*2");
  EXPECT_EQ(format_formula(*quoted), "'My Sheet'!#REF!*2");
}

// Deleting the sheet a `Sheet!#REF!` names leaves Excel's `#REF!#REF!`.
TEST(ShiftRefsRefErrorSite, RemovingTheQualifiedSheetLeavesDoubleRef) {
  const std::vector<std::string_view> order = {"Sheet1", "Ren"};
  EXPECT_EQ(ParseSheetRemovalFormula("=Ren!#REF!*2", order, /*removed_index=*/1), "#REF!#REF!*2");
  EXPECT_EQ(ParseSheetRemovalFormula("=SUM(Ren!#REF!)", order, /*removed_index=*/1), "SUM(#REF!#REF!)");
}

// A dead sheet's address never moves: not on a copy, a fill or any edit.
TEST(ShiftRefsRefErrorSite, DeadSheetAddressNeverMoves) {
  Arena arena;
  const AstNode* root = ParseOrNull("=#REF!A1", arena);
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(shift_relative_refs(*root, arena, 4, 6), root);
  const std::vector<std::string_view> order = {"Sheet1", "Sheet2"};
  const SheetRemovalTransform removal(order, /*removed_index=*/1);
  EXPECT_EQ(shift_refs(*root, arena, removal), root);
  const RowColShiftTransform row_edit("Sheet1", RowColAxis::kRow, RowColEdit::kDelete, 0, 1, true);
  EXPECT_EQ(shift_refs(*root, arena, row_edit), root);

  Arena mixed_arena;
  const AstNode* mixed = ParseOrNull("=SUM(#REF!A1:B2)+B1", mixed_arena);
  ASSERT_NE(mixed, nullptr);
  const AstNode* shifted = shift_relative_refs(*mixed, mixed_arena, 4, 5);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM(#REF!A1:B2)+G5");
}

// ---------------------------------------------------------------------------
// ast_identical
// ---------------------------------------------------------------------------

TEST(AstIdentical, SameTextTwiceIsIdenticalAndFormatsEqually) {
  for (const std::string_view src :
       {"1+2*3-A1", "SUM(A1:B2,$C$3)", "(A1)", "{1,2;3,4}", "Sheet2:Sheet3!A1:B2", "'My Sheet'!A1", "A1#",
        "LET(x,1,x+A1)", "LAMBDA(a,[b],a+b)(1,2)", "Table1[[#Data],[Col]]", "my_name", "A1:B2 B1:C3", "(A1,B2)",
        "@A1:A3", "#N/A", "\"t\"&TRUE", "-0.5%", "A:A", "1:1"}) {
    Arena left;
    Arena right;
    const AstNode* a = ParseOrNull(src, left);
    const AstNode* b = ParseOrNull(src, right);
    ASSERT_NE(a, nullptr) << src;
    ASSERT_NE(b, nullptr) << src;
    EXPECT_TRUE(ast_identical(*a, *b)) << src;
    EXPECT_EQ(format_formula(*a), format_formula(*b)) << src;
  }
}

TEST(AstIdentical, DifferenceInAnyFormattedFieldIsNotIdentical) {
  const std::pair<std::string_view, std::string_view> pairs[] = {
      {"1+2", "1-2"},
      {"A1", "$A1"},
      {"A1", "A$1"},
      {"SUM(A1)", "sum(A1)"},
      {"{1,2}", "{1;2}"},
      {"(A1)", "A1"},
      {"Sheet1!A1", "Sheet2!A1"},
      {"1", "1.5"},
      {"\"a\"", "\"A\""},
      {"A1:B2", "A1:B3"},
      {"SUM(A1)", "SUM(A1,)"},
      {"LET(x,1,x)", "LET(y,1,y)"},
      {"Table1[Col]", "Table1[Other]"},
      {"#N/A", "#DIV/0!"},
      {"TRUE", "FALSE"},
  };
  for (const auto& [lhs, rhs] : pairs) {
    Arena left;
    Arena right;
    const AstNode* a = ParseOrNull(lhs, left);
    const AstNode* b = ParseOrNull(rhs, right);
    ASSERT_NE(a, nullptr) << lhs;
    ASSERT_NE(b, nullptr) << rhs;
    EXPECT_FALSE(ast_identical(*a, *b)) << lhs << " vs " << rhs;
  }
}

TEST(AstIdentical, NumbersCompareByBits) {
  Arena arena;
  const AstNode* zero = make_literal(arena, Value::number(0.0));
  const AstNode* negative_zero = make_literal(arena, Value::number(-0.0));
  EXPECT_TRUE(ast_identical(*zero, *zero));
  EXPECT_FALSE(ast_identical(*zero, *negative_zero));
}

TEST(AstIdentical, ShiftedMasterMatchesTheMemberItWasMovedTo) {
  Arena arena;
  const AstNode* master = ParseOrNull("A1+$B$1+SUM(C1:C3)", arena);
  const AstNode* member = ParseOrNull("B3+$B$1+SUM(D3:D5)", arena);
  ASSERT_NE(master, nullptr);
  ASSERT_NE(member, nullptr);
  const AstNode* moved = shift_relative_refs(*master, arena, 2, 1);
  ASSERT_NE(moved, nullptr);
  EXPECT_TRUE(ast_identical(*moved, *member));
  EXPECT_FALSE(ast_identical(*master, *member));
}

TEST(AstIdentical, AsciiFoldComparesCallNamesWithAsciiCaseFolded) {
  Arena arena;
  const AstNode* lower = ParseOrNull("myudf(A1)*10", arena);
  const AstNode* upper = ParseOrNull("MYUDF(A1)*10", arena);
  const AstNode* accented = ParseOrNull("\u00e4fn(A1)", arena);
  const AstNode* accented_upper = ParseOrNull("\u00c4fn(A1)", arena);
  ASSERT_NE(lower, nullptr);
  ASSERT_NE(upper, nullptr);
  ASSERT_NE(accented, nullptr);
  ASSERT_NE(accented_upper, nullptr);
  EXPECT_FALSE(ast_identical(*lower, *upper));
  EXPECT_TRUE(ast_identical(*lower, *upper, CallNameFold::kAscii));
  EXPECT_FALSE(ast_identical(*accented, *accented_upper, CallNameFold::kAscii));
}

TEST(AstIdentical, ExternalReferencesAreNeverShownIdentical) {
  Arena arena;
  const AstNode* ext = ParseOrNull("[Book.xlsx]Sheet1!A1", arena);
  ASSERT_NE(ext, nullptr);
  ASSERT_EQ(ext->kind(), NodeKind::ExternalRef);
  EXPECT_FALSE(ast_identical(*ext, *ext));
}

TEST(AstIdentical, DeepTreeIsWalkedWithoutRecursion) {
  Arena arena;
  const AstNode* deep = MakeTooDeepAst(arena);
  EXPECT_TRUE(ast_identical(*deep, *deep));
}

}  // namespace
}  // namespace parser
}  // namespace formulon
