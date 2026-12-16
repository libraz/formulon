//
// Measures what keeping one parsed AST per formula cell would cost: for every
// formula in the given .xlsx files (or in a synthetic linear chain), parses the
// formula into its own arena and reports the arena bytes the AST needs next to
// the formula text, as count / mean / p50 / p95 / max and totals, plus the
// chunk bytes an arena actually holds with a 256-byte and the default first chunk,
// and with `first_chunk_for` (the size entry uses): its bytes, how many trees
// spill into a second chunk, and the AST/text ratio quantiles a factor would need.
//
// Usage: bench_ast_footprint <file.xlsx>...
//        bench_ast_footprint --chain <n>      (`=A<r>+1` down column A)
//        bench_ast_footprint --bulk           (the bench_bulk_ops formula block)
//
// A sizing tool, not a timing bench: it is not part of the regression gate.

#include <sys/resource.h>

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <fstream>
#include <iterator>
#include <string>
#include <vector>

#include "eval/builtin_names.h"
#include "io/ooxml_reader.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "workbook.h"

namespace {

// Smallest first chunk that still fits a typical AST in one allocation.
constexpr std::size_t kProbeChunkBytes = 256U;

struct Totals {
  std::vector<std::size_t> ast;
  std::size_t probe_allocated = 0;
  std::size_t default_allocated = 0;
  std::size_t sized_allocated = 0;
  std::size_t sized_one_chunk = 0;
  std::size_t sized_more_chunks = 0;
  std::vector<double> ratio;
  std::size_t text = 0;
  std::size_t failed = 0;
};

void measure(std::string_view formula_text, Totals& totals) {
  formulon::Arena arena(kProbeChunkBytes);
  const formulon::parser::AstNode* root =
      formulon::eval::parse_formula_entry(formulon::strip_formula_prefix(formula_text), arena);
  if (root == nullptr) {
    ++totals.failed;
    return;
  }
  totals.ast.push_back(arena.bytes_used());
  totals.probe_allocated += arena.bytes_allocated();
  formulon::Arena default_arena;
  formulon::eval::parse_formula_entry(formulon::strip_formula_prefix(formula_text), default_arena);
  totals.default_allocated += default_arena.bytes_allocated();
  formulon::Arena sized_arena(formulon::first_chunk_for(formula_text.size()));
  formulon::eval::parse_formula_entry(formulon::strip_formula_prefix(formula_text), sized_arena);
  totals.sized_allocated += sized_arena.bytes_allocated();
  ++(sized_arena.chunk_count() <= 1U ? totals.sized_one_chunk : totals.sized_more_chunks);
  totals.ratio.push_back(static_cast<double>(arena.bytes_used()) / static_cast<double>(formula_text.size()));
  totals.text += formula_text.size();
}

void measure_workbook(const formulon::Workbook& wb, Totals& totals) {
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    const formulon::Sheet& sheet = wb.sheet(s);
    for (const formulon::CellAddress cell : sheet.all_formula_cells()) {
      const formulon::Cell* data = sheet.cell_at(cell.row, cell.col);
      if (data != nullptr && !data->formula_text.empty()) {
        measure(data->formula_text, totals);
      }
    }
  }
}

long max_rss_kib() {
  rusage usage{};
  getrusage(RUSAGE_SELF, &usage);
  return usage.ru_maxrss;
}

void report(const char* label, Totals& totals) {
  std::vector<std::size_t>& v = totals.ast;
  std::sort(v.begin(), v.end());
  std::size_t sum = 0;
  for (const std::size_t b : v) {
    sum += b;
  }
  const auto at = [&v](double q) { return v.empty() ? 0U : v[static_cast<std::size_t>(q * (v.size() - 1U))]; };
  std::vector<double>& r = totals.ratio;
  std::sort(r.begin(), r.end());
  const auto ratio_at = [&r](double q) { return r.empty() ? 0.0 : r[static_cast<std::size_t>(q * (r.size() - 1U))]; };
  std::printf(
      "%s\tformulas=%zu\tfailed=%zu\tast_total=%zu\ttext_total=%zu\tmean=%.1f\tp50=%zu\tp95=%zu\tmax=%zu"
      "\talloc_256=%zu\talloc_default=%zu\talloc_sized=%zu\tsized_one_chunk=%zu\tsized_more_chunks=%zu"
      "\tratio_p50=%.1f\tratio_p90=%.1f\tratio_p95=%.1f\n",
      label, v.size(), totals.failed, sum, totals.text, v.empty() ? 0.0 : static_cast<double>(sum) / v.size(), at(0.5),
      at(0.95), v.empty() ? 0U : v.back(), totals.probe_allocated, totals.default_allocated, totals.sized_allocated,
      totals.sized_one_chunk, totals.sized_more_chunks, ratio_at(0.5), ratio_at(0.9), ratio_at(0.95));
}

}  // namespace

int main(int argc, char* argv[]) {
  Totals all;
  if (argc >= 3 && std::strcmp(argv[1], "--chain") == 0) {
    const auto n = static_cast<std::uint32_t>(std::strtoul(argv[2], nullptr, 10));
    for (std::uint32_t r = 1; r < n; ++r) {
      measure("=A" + std::to_string(r) + "+1", all);
    }
    report("chain", all);
    return 0;
  }
  if (argc >= 2 && std::strcmp(argv[1], "--bulk") == 0) {
    for (std::uint32_t r = 1; r <= 400U; ++r) {
      const std::string n = std::to_string(r);
      for (int c = 0; c < 25; ++c) {
        measure("=A" + n + "*2+SUM($A" + n + ":$E" + n + ")-IF(B" + n + ">100,ROUND(C" + n + "/3,2),VLOOKUP(A" + n +
                    ",$A$1:$C$400,2,FALSE))",
                all);
      }
    }
    report("bulk", all);
    return 0;
  }
  std::size_t files = 0;
  std::size_t unreadable = 0;
  for (int i = 1; i < argc; ++i) {
    std::ifstream in(argv[i], std::ios::binary);
    std::vector<std::uint8_t> bytes((std::istreambuf_iterator<char>(in)), std::istreambuf_iterator<char>());
    formulon::io::ByteSpan span;
    span.data = bytes.data();
    span.size = bytes.size();
    auto read = formulon::io::read_ooxml(span);
    if (!read.has_value()) {
      ++unreadable;
      continue;
    }
    ++files;
    measure_workbook(read.value().workbook, all);
  }
  std::printf("files=%zu\tunreadable=%zu\tmax_rss_kib=%ld\n", files, unreadable, max_rss_kib());
  report("corpus", all);
  return 0;
}
