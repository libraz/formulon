//
// Parser tests for the spilled-range postfix operator `#`.
//
// The `#` is a postfix operator that attaches to a single-cell `Ref` atom
// and yields a `NodeKind::SpillRef`. The shape rules tested here:
//
//   * `=A1#`         -> single SpillRef atom.
//   * `=Sheet1!A1#`  -> qualified SpillRef.
//   * `=#`           -> still UnsupportedConstruct (Hash as a primary).
//   * `=A1:B2#`      -> `#` over the whole `cell:cell` area (a computed anchor).
//   * `=A1#:B2`      -> a range with a spill-reference endpoint.
//
// The anchor may also be computed rather than written out. Excel accepts
// `#` after anything that names a reference -- a call, a name, a
// parenthesised reference -- and refuses it after a literal, so those two
// groups are tested separately.

#include <algorithm>
#include <string_view>

#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "parser/ast_format.h"
#include "parser/parse_error.h"
#include "parser/parser.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {
namespace {

bool HasErrorCode(const std::vector<ParseError>& errs, ParseErrorCode code) {
  return std::any_of(errs.begin(), errs.end(), [code](const ParseError& e) { return e.code == code; });
}

TEST(SpillRef, A1HashParsesAsSpillRef) {
  Arena a;
  Parser p("=A1#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty()) << "unexpected errors";
  EXPECT_EQ(root->kind(), NodeKind::SpillRef);
  // Sanity: the anchor reference round-trips to canonical A1.
  EXPECT_EQ(dump_sexpr(*root), "(spill-ref A1#)");
}

TEST(SpillRef, AbsoluteAnchorParses) {
  // The anchor's $ markers are preserved on the SpillRef payload so the
  // dumper round-trips them exactly like an ordinary Ref.
  Arena a;
  Parser p("=$B$5#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(root->kind(), NodeKind::SpillRef);
  EXPECT_EQ(dump_sexpr(*root), "(spill-ref $B$5#)");
}

TEST(SpillRef, QualifiedHashParses) {
  Arena a;
  Parser p("=Sheet2!A1#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(root->kind(), NodeKind::SpillRef);
  EXPECT_EQ(dump_sexpr(*root), "(spill-ref Sheet2!A1#)");
}

TEST(SpillRef, BareHashStillErrors) {
  // `=#` has no Excel meaning. The tokenizer only emits TokenKind::Hash
  // when the byte is adjacent to a preceding CellRef; standalone `#`
  // falls through the error-literal path and surfaces as an Invalid
  // token (LexerInvalidErrorLiteral) plus a parser UnexpectedToken
  // diagnostic. Either is acceptable for this guard — what matters is
  // that the parser does not silently accept the bare `#`.
  Arena a;
  Parser p("=#", a);
  (void)p.parse();
  ASSERT_FALSE(p.errors().empty());
  EXPECT_TRUE(HasErrorCode(p.errors(), ParseErrorCode::LexerInvalidErrorLiteral) ||
              HasErrorCode(p.errors(), ParseErrorCode::UnexpectedToken) ||
              HasErrorCode(p.errors(), ParseErrorCode::UnsupportedConstruct));
}

TEST(SpillRef, CellPairHashIsOneAreaToken) {
  // `=D1:F3#`: the `#` applies to the whole `cell:cell` area, which is a two-operand range under a computed
  // anchor; `(D1:F3)#` is the same tree.
  for (const char* src : {"=D1:F3#", "=(D1:F3)#"}) {
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_TRUE(p.errors().empty()) << src;
    ASSERT_EQ(root->kind(), NodeKind::SpillRef) << src;
    ASSERT_NE(root->as_spill_ref_anchor_expr(), nullptr) << src;
    EXPECT_EQ(root->as_spill_ref_anchor_expr()->kind(), NodeKind::RangeOp) << src;
    EXPECT_EQ(dump_sexpr(*root), "(spill-ref (range (ref D1) (ref F3))#)") << src;
  }
}

TEST(SpillRef, SpillEndpointsOfAColonRange) {
  struct Row {
    const char* src;
    const char* tree;
  };
  const Row rows[] = {
      {"=F1#:D3", "(range (spill-ref F1#) (ref D3))"},
      {"=F1#:H1#", "(range (spill-ref F1#) (spill-ref H1#))"},
      {"=F1#:F1#", "(range (spill-ref F1#) (spill-ref F1#))"},
      {"=F1#:$D$3", "(range (spill-ref F1#) (ref $D$3))"},
      {"=D3:(F1#)", "(range (ref D3) (spill-ref F1#))"},
      {"=(F1#):D3", "(range (spill-ref F1#) (ref D3))"},
      {"=A1:D3:F1#", "(range (ref A1) (ref D3) (spill-ref F1#))"},
      {"=anc#:D3", "(range (spill-ref (name anc)#) (ref D3))"},
      {"=D3:anc#", "(range (ref D3) (spill-ref (name anc)#))"},
      {"=F1#:INDEX(D1:D3,3)", "(range (spill-ref F1#) (call INDEX (range (ref D1) (ref D3)) (num 3)))"},
      {"=OFFSET(F1,0,0)#:D3", "(range (spill-ref (call OFFSET (ref F1) (num 0) (num 0))#) (ref D3))"},
      {"=D1:Sheet2!F1#", "(range (ref D1) (spill-ref Sheet2!F1#))"},
  };
  for (const Row& row : rows) {
    Arena a;
    Parser p(row.src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << row.src;
    EXPECT_TRUE(p.errors().empty()) << row.src;
    EXPECT_EQ(dump_sexpr(*root), row.tree) << row.src;
  }
}

TEST(SpillRef, SpillOperandOfTheSpaceIntersection) {
  Arena a;
  Parser p("=SUM(F1# D1:G1)", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(dump_sexpr(*root), "(call SUM (intersect (spill-ref F1#) (range (ref D1) (ref G1))))");
}

TEST(SpillRef, AreaHashAsEndpointOfALongerRange) {
  // The area token closes at `#`, so a further `:` starts a new range over the spill-reference result.
  Arena a;
  Parser p("=D1:F3#:G5", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(dump_sexpr(*root), "(range (spill-ref (range (ref D1) (ref F3))#) (ref G5))");
}

TEST(SpillRef, HashAsLhsOfColonParses) {
  // `=A1#:B2`: the `#` binds first, yielding SpillRef(A1) as the left endpoint of `:`.
  Arena a;
  Parser p("=A1#:B2", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(dump_sexpr(*root), "(range (spill-ref A1#) (ref B2))");
}

TEST(SpillRef, ShapesWithoutASingleAnchorStayRefused) {
  for (const char* src :
       {"=(A1:B2:C3)#", "=(A1,B1)#", "=(A1 B1)#", "=F1#:1", "=F1#:\"x\"", "=F1#:.D3", "=D1:.F1#", "=(F1#:D3)#"}) {
    Arena a;
    Parser p(src, a);
    (void)p.parse();
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

TEST(SpillRef, ColonErrorRangeCountsUtf16Units) {
  // U+1F600 is two UTF-16 units: the `:` after `F1#` sits at unit 8.
  Arena a;
  Parser p("\"\xF0\x9F\x98\x80\"&F1#:1", a);
  (void)p.parse();
  const auto it = std::find_if(p.errors().begin(), p.errors().end(),
                               [](const ParseError& e) { return e.code == ParseErrorCode::InvalidRange; });
  ASSERT_NE(it, p.errors().end());
  EXPECT_EQ(it->range.start, 8U);
}

TEST(SpillRef, HashAfterFullColumnIsRejected) {
  // `=A:A` is a full-column Ref formed by `Ident Colon Ident` — neither
  // side is a CellRef token, so the tokenizer's `last_cellref_end_byte_`
  // never updates and the trailing `#` falls through the error-literal
  // path (Invalid + LexerInvalidErrorLiteral). The net effect is the
  // same as in production Mac Excel: `=A:A#` is rejected. We accept any
  // of the relevant diagnostic codes here.
  Arena a;
  Parser p("=A:A#", a);
  (void)p.parse();
  ASSERT_FALSE(p.errors().empty());
  EXPECT_TRUE(HasErrorCode(p.errors(), ParseErrorCode::LexerInvalidErrorLiteral) ||
              HasErrorCode(p.errors(), ParseErrorCode::UnexpectedToken) ||
              HasErrorCode(p.errors(), ParseErrorCode::UnsupportedConstruct));
}

TEST(SpillRef, ArithmeticBetweenSpillRefs) {
  // Two SpillRefs combined arithmetically: `=A1#+B1#`. The `#` postfix is
  // tighter than `+`, so the AST is `BinaryOp(+, SpillRef(A1), SpillRef(B1))`.
  Arena a;
  Parser p("=A1#+B1#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(root->kind(), NodeKind::BinaryOp);
  EXPECT_EQ(dump_sexpr(*root), "(binary + (spill-ref A1#) (spill-ref B1#))");
}

TEST(SpillRef, CallAnchorParsesAsComputedSpillRef) {
  // `OFFSET(A1,1,0)#`: the anchor is whatever the call names, so the node
  // carries the sub-expression rather than a Reference.
  Arena a;
  Parser p("=OFFSET(A1,1,0)#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty()) << "unexpected errors";
  ASSERT_EQ(root->kind(), NodeKind::SpillRef);
  ASSERT_NE(root->as_spill_ref_anchor_expr(), nullptr);
  EXPECT_EQ(root->as_spill_ref_anchor_expr()->kind(), NodeKind::Call);
  EXPECT_EQ(dump_sexpr(*root), "(spill-ref (call OFFSET (ref A1) (num 1) (num 0))#)");
}

TEST(SpillRef, WrittenOutAnchorCarriesNoExpression) {
  // The literal form keeps its Reference inline; the two forms are told
  // apart by the anchor-expression accessor being null.
  Arena a;
  Parser p("=A1#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_EQ(root->kind(), NodeKind::SpillRef);
  EXPECT_EQ(root->as_spill_ref_anchor_expr(), nullptr);
}

TEST(SpillRef, ParenthesisedRefAnchorParses) {
  // `(A4)#` -- the parentheses collapse, so this reaches the operator as
  // an ordinary written-out anchor.
  Arena a;
  Parser p("=(A4)#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  ASSERT_EQ(root->kind(), NodeKind::SpillRef);
  EXPECT_EQ(dump_sexpr(*root), "(spill-ref A4#)");
}

TEST(SpillRef, NameAnchorParsesAsComputedSpillRef) {
  // A defined name or a LET binding can anchor a spill.
  Arena a;
  Parser p("=Anchor#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  ASSERT_EQ(root->kind(), NodeKind::SpillRef);
  ASSERT_NE(root->as_spill_ref_anchor_expr(), nullptr);
  EXPECT_EQ(root->as_spill_ref_anchor_expr()->kind(), NodeKind::NameRef);
}

TEST(SpillRef, NestedCallAnchorParses) {
  Arena a;
  Parser p("=OFFSET(OFFSET(A1,3,0),0,0)#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  ASSERT_EQ(root->kind(), NodeKind::SpillRef);
  EXPECT_NE(root->as_spill_ref_anchor_expr(), nullptr);
}

TEST(SpillRef, ParenthesisedArithmeticAnchorIsRejected) {
  // A closing parenthesis arms the operator, so `(1+2)#` reaches the
  // parser as a `#` over an arithmetic result. Excel refuses that at
  // entry; here it is an unsupported construct.
  Arena a;
  Parser p("=(1+2)#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(HasErrorCode(p.errors(), ParseErrorCode::UnsupportedConstruct));
}

TEST(SpillRef, LiteralAnchorIsRejected) {
  // Excel refuses `1#` and `"A1"#` at entry: neither names a reference.
  // Nothing arms the operator after a number or a string, so the `#` is
  // read as the opening byte of an error literal and fails there instead
  // of reaching the postfix rule. Either way the formula does not parse,
  // which is the contract these spellings need.
  for (const char* src : {"=1#", "=\"A1\"#"}) {
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_FALSE(p.errors().empty()) << src;
  }
}

TEST(SpillRef, ErrorLiteralAfterAnAnchorTailStillLexes) {
  // Widening the `#` disambiguation must not swallow an error literal that
  // merely follows a call or a name. An operator always separates them, so
  // `#` there still opens `#REF!`.
  for (const char* src : {"=SUM(A1)+#REF!", "=Anchor+#N/A", "=A1+#REF!", "=#REF!"}) {
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_TRUE(p.errors().empty()) << src;
  }
}

TEST(SpillRef, RefErrorAnchorParses) {
  for (const char* src : {"=SUM(#REF!#)", "=Sheet3!#REF!#", "=#REF!D5#"}) {
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_TRUE(p.errors().empty()) << src;
    EXPECT_EQ(format_formula(*root), std::string_view(src).substr(1)) << src;
  }
  Arena a;
  Parser p("=#REF!#", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  EXPECT_EQ(root->kind(), NodeKind::SpillRef);
}

TEST(SpillRef, RefErrorFollowedByErrorLiteralStillLexes) {
  for (const char* src : {"=#REF!#REF!", "=#REF!#N/A"}) {
    Arena a;
    Parser p(src, a);
    (void)p.parse();
    EXPECT_FALSE(HasErrorCode(p.errors(), ParseErrorCode::UnsupportedConstruct)) << src;
  }
}

}  // namespace
}  // namespace parser
}  // namespace formulon
