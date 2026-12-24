// The ` ` intersection of a whole column and a whole row is a bounded rectangle for dependency extraction.

#include <algorithm>

#include "dep_extractor_test_helpers.h"
#include "eval/dep_extractor.h"
#include "gtest/gtest.h"
#include "utils/arena.h"
#include "workbook.h"

namespace formulon::eval {
namespace {
using namespace dep_extractor_test_helpers;

ExtractedDeps Extract(const Workbook& wb, const char* formula, Arena& arena) {
  const parser::AstNode* root = ParseFormula(formula, arena);
  EXPECT_NE(root, nullptr) << formula;
  return extract_deps(*root, CellNodeId{0U, 9U, 9U}, wb);
}

TEST(DepExtractorIntersection, AWholeColumnMeetingAWholeRowIsAStaticCriteriaRange) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"SUMIF(A:A 1:1,\">0\",B1)", "SUMIF(A:A 1:5,\">0\",B1)", "SUMIF(1:1 A:C,\">0\",B1)"}) {
    Arena arena;
    const ExtractedDeps deps = Extract(wb, formula, arena);
    EXPECT_FALSE(deps.has_dynamic_reference) << formula;
  }
}

TEST(DepExtractorIntersection, TwoWholeColumnsMeetInAWholeColumn) {
  Workbook wb = Workbook::create();
  Arena arena;
  const ExtractedDeps deps = Extract(wb, "SUMIF(A:B B:C,\">0\",D1)", arena);
  EXPECT_TRUE(deps.has_dynamic_reference);
}

}  // namespace
}  // namespace formulon::eval
