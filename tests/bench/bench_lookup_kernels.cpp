//
// Lookup kernel micro-benchmarks: XLOOKUP / XMATCH approximate, binary and
// wildcard search over a sorted 10,000-row text column, SUMIFS over 10,000
// rows, and per-element INDEX / CHOOSE over large arrays. Each formula is
// parsed once; only evaluation is timed.
//
// Usage: bench_lookup_kernels [--json <path>]
//
// Not part of the regression gate (no baseline entry).

#define ANKERL_NANOBENCH_IMPLEMENT
#include <nanobench.h>

#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <fstream>
#include <string>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace {

constexpr std::uint32_t kRows = 10000U;

// Zero-padded keys sort the same as text: A ascending, C descending, B numbers;
// D cycles 0..6 and E cycles through five text categories, as SUMIFS criteria.
formulon::Workbook BuildFixture() {
  formulon::Workbook wb = formulon::Workbook::create();
  formulon::Sheet& sh = wb.sheet(0);
  for (std::uint32_t r = 0; r < kRows; ++r) {
    char key[16];
    std::snprintf(key, sizeof(key), "key%05u", r * 2U);
    sh.set_cell_value(r, 0U, formulon::Value::text(key));
    sh.set_cell_value(r, 1U, formulon::Value::number(static_cast<double>(r)));
    std::snprintf(key, sizeof(key), "key%05u", (kRows - 1U - r) * 2U);
    sh.set_cell_value(r, 2U, formulon::Value::text(key));
    sh.set_cell_value(r, 3U, formulon::Value::number(static_cast<double>(r % 7U)));
    std::snprintf(key, sizeof(key), "cat%u", r % 5U);
    sh.set_cell_value(r, 4U, formulon::Value::text(key));
  }
  return wb;
}

void RunScenario(ankerl::nanobench::Bench& bench, const std::string& name, std::string_view src,
                 const formulon::eval::EvalContext& ctx) {
  formulon::Arena parse_arena;
  formulon::parser::Parser parser(src, parse_arena);
  const formulon::parser::AstNode* root = parser.parse();
  if (root == nullptr) {
    std::fprintf(stderr, "bench_lookup_kernels: parse failed for: %.*s\n", static_cast<int>(src.size()), src.data());
    std::abort();
  }
  bench.run(name, [&]() {
    formulon::Arena eval_arena;
    auto result = formulon::eval::evaluate(*root, eval_arena, formulon::eval::default_registry(), ctx);
    ankerl::nanobench::doNotOptimizeAway(result);
  });
}

}  // namespace

int main(int argc, char* argv[]) {
  std::string json_path;
  for (int i = 1; i < argc; ++i) {
    if (std::strcmp(argv[i], "--json") == 0 && i + 1 < argc) {
      json_path = argv[++i];
    }
  }

  formulon::Workbook wb = BuildFixture();
  const formulon::eval::EvalContext ctx(wb.sheet(0));

  ankerl::nanobench::Bench bench;
  bench.title("lookup_kernels").unit("eval").warmup(20).relative(true).minEpochIterations(20);

  // Odd suffixes miss every key, so the approximate modes resolve to a neighbour.
  RunScenario(bench, "XLOOKUP text next smaller (match -1)", "=XLOOKUP(\"key07777\",A1:A10000,B1:B10000,,-1)", ctx);
  RunScenario(bench, "XLOOKUP text next larger (match 1)", "=XLOOKUP(\"key07777\",A1:A10000,B1:B10000,,1)", ctx);
  RunScenario(bench, "XLOOKUP text binary ascending (search 2)", "=XLOOKUP(\"key07778\",A1:A10000,B1:B10000,,0,2)",
              ctx);
  RunScenario(bench, "XLOOKUP text binary descending (search -2)", "=XLOOKUP(\"key07778\",C1:C10000,B1:B10000,,0,-2)",
              ctx);
  RunScenario(bench, "XMATCH text binary ascending, 1000 keys",
              "=XMATCH(\"key\"&TEXT(SEQUENCE(1000,1,0,20),\"00000\"),A1:A10000,0,2)", ctx);
  // The first match is in the last few rows, so the wildcard scan compares almost every cell, case-folded.
  RunScenario(bench, "XMATCH wildcard mixed case (match 2)", "=XMATCH(\"KeY1999*\",A1:A10000,2)", ctx);
  RunScenario(bench, "SUMIFS 2 criteria, 10000 rows", "=SUMIFS(B1:B10000,D1:D10000,\">2\",E1:E10000,\"cat3\")", ctx);
  RunScenario(bench, "SUMIFS 3 criteria, 10000 rows",
              "=SUMIFS(B1:B10000,D1:D10000,\">2\",E1:E10000,\"CAT3\",A1:A10000,\"<key15000\")", ctx);
  RunScenario(bench, "INDEX per element, 10000 rows", "=INDEX(B1:B10000,SEQUENCE(10000))", ctx);
  RunScenario(bench, "CHOOSE per element, 10000 rows",
              "=CHOOSE(MOD(SEQUENCE(10000),3)+1,A1:A10000,B1:B10000,C1:C10000)", ctx);

  if (!json_path.empty()) {
    std::ofstream out(json_path);
    ankerl::nanobench::render(ankerl::nanobench::templates::json(), bench, out);
  }
  return 0;
}
