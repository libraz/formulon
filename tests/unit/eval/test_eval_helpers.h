//
// Shared profile-aware evaluation helpers for unit tests. Keep profile
// selection visible at call sites so Mac/Windows behavior expectations do not
// silently track the runtime default.

#ifndef FORMULON_TESTS_UNIT_EVAL_TEST_EVAL_HELPERS_H_
#define FORMULON_TESTS_UNIT_EVAL_TEST_EVAL_HELPERS_H_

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
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace test {

inline constexpr ExcelProfile mac_profile() noexcept {
  return mac_365_ja_jp_profile();
}

inline constexpr ExcelProfile win_profile() noexcept {
  return win_365_ja_jp_profile();
}

inline Workbook workbook_with_profile(ExcelProfile profile) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  return wb;
}

inline Workbook mac_workbook() {
  return workbook_with_profile(mac_profile());
}

inline Workbook win_workbook() {
  return workbook_with_profile(win_profile());
}

inline EvalContext context_with_profile(ExcelProfile profile) {
  return EvalContext().with_excel_profile(profile);
}

inline EvalContext mac_context() {
  return context_with_profile(mac_profile());
}

inline EvalContext win_context() {
  return context_with_profile(win_profile());
}

inline EvalContext host_context(ExcelHost host) {
  return context_with_profile(host == ExcelHost::kMac365 ? mac_365_ja_jp_profile() : win_365_ja_jp_profile());
}

inline EvalContext context_with_profile(const Workbook& wb, const Sheet& sheet, EvalState& state,
                                        ExcelProfile profile) {
  return EvalContext(wb, sheet, state).with_excel_profile(profile);
}

inline EvalContext mac_context(const Workbook& wb, const Sheet& sheet, EvalState& state) {
  return context_with_profile(wb, sheet, state, mac_profile());
}

inline EvalContext win_context(const Workbook& wb, const Sheet& sheet, EvalState& state) {
  return context_with_profile(wb, sheet, state, win_profile());
}

inline EvalContext workbook_context(const Workbook& wb, const Sheet& sheet, EvalState& state) {
  return EvalContext(wb, sheet, state).with_excel_profile(wb.excel_profile());
}

// `src` in `ctx`. The result lives in `eval_arena`; a formula with a parse error fails the test.
inline Value EvalUnder(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  EXPECT_TRUE(p.errors().empty()) << "parse errors for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, *eval_arena, default_registry(), ctx);
}

// As above for a formula that may hold a parse error. The result is good until the next call with the same `arenas`.
struct EvalArenas {
  Arena parse;
  Arena eval;
};

inline Value EvalReusing(std::string_view src, EvalArenas& arenas, const EvalContext& ctx) {
  arenas.parse.reset();
  arenas.eval.reset();
  parser::Parser p(src, arenas.parse);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, arenas.eval, default_registry(), ctx);
}

// Each of these is good until its own next call.
inline Value EvalWith(std::string_view src, const EvalContext& ctx) {
  static thread_local EvalArenas arenas;
  return EvalReusing(src, arenas, ctx);
}

inline Value EvalMac(std::string_view src) {
  static thread_local EvalArenas arenas;
  return EvalReusing(src, arenas, mac_context());
}

inline Value EvalMac1904(std::string_view src) {
  static thread_local EvalArenas arenas;
  return EvalReusing(src, arenas, mac_context().with_date1904(true));
}

inline Value EvalMacIn(std::string_view src, const Workbook& wb, const Sheet& current) {
  static thread_local EvalArenas arenas;
  EvalState state;
  return EvalReusing(src, arenas, mac_context(wb, current, state));
}

// Under the profile of `wb`.
inline Value EvalWorkbookIn(std::string_view src, const Workbook& wb, const Sheet& current) {
  static thread_local EvalArenas arenas;
  EvalState state;
  return EvalReusing(src, arenas, workbook_context(wb, current, state));
}

}  // namespace test
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_TESTS_UNIT_EVAL_TEST_EVAL_HELPERS_H_
