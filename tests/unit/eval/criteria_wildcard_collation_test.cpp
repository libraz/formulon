// Wildcard criteria compare their literal characters by `=` collation class:
// non-ASCII letters fold case (É/é, ẞ/ß, Ω/ω) while ß stays apart from ss
// and İ/ı stay apart from I/i. Measured on Mac Excel ja_JP, fr_FR, de_DE and
// ru_RU through COUNTIF; the other criteria consumers share the matcher.

#include <array>
#include <cstddef>
#include <cstdint>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

struct ProfileCase {
  ExcelProfile profile;
  const char* id;
};

constexpr std::array<ProfileCase, 5> kProfiles = {{
    {mac_365_ja_jp_profile(), "mac-365-ja_JP"},
    {ExcelProfile{ExcelHost::kMac365, ExcelLocale::kFrFR}, "mac-365-fr_FR"},
    {ExcelProfile{ExcelHost::kMac365, ExcelLocale::kDeDE}, "mac-365-de_DE"},
    {win_365_ja_jp_profile(), "win-365-ja_JP"},
    {win_365_en_us_profile(), "win-365-en_US"},
}};

// A1:B7 is a database (header row, names, powers of two); D1:D2 a criteria
// range whose D2 each test writes.
Workbook MakeBook() {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  constexpr std::array<std::string_view, 6> kNames = {"éa", "straße", "ωa", "İa", "ıa", "ab"};
  s.set_cell_value(0, 0, Value::text("name"));
  s.set_cell_value(0, 1, Value::text("n"));
  double n = 1.0;
  for (std::size_t i = 0; i < kNames.size(); ++i) {
    s.set_cell_value(static_cast<std::uint32_t>(i + 1U), 0, Value::text(kNames[i]));
    s.set_cell_value(static_cast<std::uint32_t>(i + 1U), 1, Value::number(n));
    n *= 2.0;
  }
  s.set_cell_value(0, 3, Value::text("name"));
  return wb;
}

double Eval(std::string_view src, const Workbook& wb, ExcelProfile profile) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << src;
  if (root == nullptr) {
    return -1.0;
  }
  EvalState state;
  const EvalContext ctx = test::context_with_profile(wb, wb.sheet(0), state, profile);
  const Value v = evaluate(*root, eval_arena, default_registry(), ctx);
  EXPECT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
  return v.is_number() ? v.as_number() : -1.0;
}

TEST(CriteriaWildcardCollation, NonAsciiLettersFoldCaseInEveryConsumer) {
  for (const ProfileCase& pc : kProfiles) {
    SCOPED_TRACE(pc.id);
    Workbook wb = MakeBook();
    EXPECT_EQ(Eval("=COUNTIF(A2:A7,\"É*\")", wb, pc.profile), 1.0);
    EXPECT_EQ(Eval("=COUNTIF(A2:A7,\"<>É*\")", wb, pc.profile), 5.0);
    EXPECT_EQ(Eval("=SUMIF(A2:A7,\"STRAẞ*\",B2:B7)", wb, pc.profile), 2.0);
    EXPECT_EQ(Eval("=AVERAGEIF(A2:A7,\"Ω?\",B2:B7)", wb, pc.profile), 4.0);
    wb.sheet(0).set_cell_value(1, 3, Value::text("É*"));
    EXPECT_EQ(Eval("=DCOUNT(A1:B7,\"n\",D1:D2)", wb, pc.profile), 1.0);
  }
}

TEST(CriteriaWildcardCollation, SharpSAndDottedIStayApart) {
  for (const ProfileCase& pc : kProfiles) {
    SCOPED_TRACE(pc.id);
    const Workbook wb = MakeBook();
    EXPECT_EQ(Eval("=COUNTIF(A2:A7,\"STRASS*\")", wb, pc.profile), 0.0);
    EXPECT_EQ(Eval("=COUNTIF(A2:A7,\"I*\")", wb, pc.profile), 0.0);
    EXPECT_EQ(Eval("=COUNTIF(A2:A7,\"i*\")", wb, pc.profile), 0.0);
    EXPECT_EQ(Eval("=COUNTIF(A2:A7,\"A*\")", wb, pc.profile), 1.0);
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
