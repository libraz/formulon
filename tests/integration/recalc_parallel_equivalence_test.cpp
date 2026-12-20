// Serial and parallel recalculation agree on every book of the fixture tree.
//
// Each book loads twice; one copy runs `recalc_full`, the other
// `recalc_full_parallel` with eight workers, both under the same pinned clock.
// The two results must match bit for bit: the recalc status, every populated
// coordinate's formula text and value (number bits, text bytes, bool, error
// code), the error details, the spilled-element details, the committed spill
// rectangles and the blocked spill anchors. Books whose formulas draw random
// numbers are skipped, since no seed makes the two runs draw the same ones.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <filesystem>
#include <fstream>
#include <iterator>
#include <map>
#include <ostream>
#include <set>
#include <sstream>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "sheet.h"
#include "utils/date_time.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif
#ifndef FORMULON_ORACLE_DIR
#error "FORMULON_ORACLE_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

namespace fs = std::filesystem;

constexpr std::size_t kMinCorpusFiles = 1000;
constexpr std::uint32_t kParallelThreads = 8;

/// The most books one shard recalculates, so each shard stays well inside the SLOW timeout.
constexpr std::size_t kMaxShardFiles = 60;

struct Shard {
  std::string name;
  std::vector<std::string> files;  // absolute paths
};

void PrintTo(const Shard& shard, std::ostream* os) {
  *os << shard.name;
}

std::string SafeName(const std::string& raw) {
  std::string out = raw;
  for (char& c : out) {
    const bool alnum = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
    if (!alnum) {
      c = '_';
    }
  }
  return out.empty() ? std::string("_") : out;
}

bool IsBook(const fs::path& path) {
  const std::string ext = path.extension().string();
  return ext == ".xlsx" || ext == ".xlsb" || ext == ".xlsm";
}

// Groups every book under the two roots by its parent directory, then splits
// each group into chunks of at most `kMaxShardFiles`.
std::vector<Shard> ComputeShards() {
  std::map<std::string, std::vector<std::string>> by_group;
  const std::vector<std::pair<std::string, fs::path>> roots = {{"fixtures", fs::path(FORMULON_FIXTURES_DIR)},
                                                               {"oracle", fs::path(FORMULON_ORACLE_DIR)}};
  for (const auto& [tag, root] : roots) {
    std::error_code ec;
    if (!fs::is_directory(root, ec)) {
      continue;
    }
    for (const auto& entry : fs::recursive_directory_iterator(root, ec)) {
      if (!entry.is_regular_file() || !IsBook(entry.path())) {
        continue;
      }
      const std::string dir = fs::relative(entry.path().parent_path(), root).generic_string();
      by_group[tag + "/" + dir].push_back(entry.path().string());
    }
  }
  std::vector<Shard> shards;
  std::set<std::string> used;
  for (auto& [group, files] : by_group) {
    std::sort(files.begin(), files.end());
    const std::string base = SafeName(group);
    const std::size_t chunks = (files.size() + kMaxShardFiles - 1U) / kMaxShardFiles;
    for (std::size_t c = 0; c < chunks; ++c) {
      std::string name = chunks == 1U ? base : base + "_" + std::to_string(c + 1U);
      while (!used.insert(name).second) {
        name += "_";
      }
      const auto first = files.begin() + static_cast<std::ptrdiff_t>(c * kMaxShardFiles);
      const auto last = files.begin() + static_cast<std::ptrdiff_t>(std::min(files.size(), (c + 1U) * kMaxShardFiles));
      shards.push_back(Shard{name, std::vector<std::string>(first, last)});
    }
  }
  return shards;
}

bool ReadBytes(const std::string& path, std::vector<std::uint8_t>& out) {
  std::ifstream in(path, std::ios::binary);
  if (!in) {
    return false;
  }
  out.assign(std::istreambuf_iterator<char>(in), std::istreambuf_iterator<char>());
  return true;
}

io::ByteSpan Span(const std::vector<std::uint8_t>& bytes) {
  return io::ByteSpan{bytes.data(), bytes.size()};
}

bool Load(const std::vector<std::uint8_t>& bytes, bool xlsb, Workbook& out) {
  if (xlsb) {
    auto r = io::xlsb::read_xlsb(Span(bytes));
    if (!r) {
      return false;
    }
    out = std::move(r.value().workbook);
  } else {
    auto r = io::read_ooxml(Span(bytes));
    if (!r) {
      return false;
    }
    out = std::move(r.value().workbook);
  }
  return true;
}

// One populated coordinate, reduced to comparable bytes.
struct CellRecord {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  std::string formula;
  ValueKind kind = ValueKind::Blank;
  std::string payload;  // number bits, text bytes, bool or error code

  friend bool operator==(const CellRecord& a, const CellRecord& b) {
    return std::tie(a.row, a.col, a.formula, a.kind, a.payload) == std::tie(b.row, b.col, b.formula, b.kind, b.payload);
  }
};

std::string Describe(const CellRecord& c) {
  std::ostringstream os;
  os << "R" << c.row << "C" << c.col << " kind=" << static_cast<int>(c.kind) << " formula=" << c.formula << " payload=";
  for (const char ch : c.payload) {
    os << std::hex << static_cast<int>(static_cast<unsigned char>(ch)) << ' ';
  }
  return os.str();
}

void CollectCell(const Sheet::RangeCell& cell, void* ctx) {
  CellRecord rec;
  rec.row = cell.row;
  rec.col = cell.col;
  rec.formula = std::string(cell.formula_text);
  rec.kind = cell.value.kind();
  switch (rec.kind) {
    case ValueKind::Number: {
      const double d = cell.value.as_number();
      std::uint64_t bits = 0;
      std::memcpy(&bits, &d, sizeof bits);
      rec.payload = std::to_string(bits);
      break;
    }
    case ValueKind::Text:
      rec.payload = std::string(cell.value.as_text());
      break;
    case ValueKind::Bool:
      rec.payload = cell.value.as_boolean() ? "1" : "0";
      break;
    case ValueKind::Error:
      rec.payload = std::to_string(static_cast<int>(cell.value.as_error()));
      break;
    default:
      break;
  }
  static_cast<std::vector<CellRecord>*>(ctx)->push_back(std::move(rec));
}

std::vector<CellRecord> Cells(const Sheet& sheet) {
  std::vector<CellRecord> out;
  std::uint64_t cursor = 0;
  while (cursor != Sheet::kCellCursorEnd) {
    cursor =
        sheet.cells_in_range(0U, 0U, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U, cursor, 4096U, &CollectCell, &out);
  }
  return out;
}

std::string DetailKey(const CellAddress& a, const CellErrorDetail& d) {
  std::ostringstream os;
  os << a.row << ',' << a.col << ':' << static_cast<int>(d.code) << '/' << static_cast<int>(d.shape) << '/'
     << d.sub_type << '/' << d.iftab << '/' << d.ptg << '/' << static_cast<int>(d.binop);
  return os.str();
}

std::vector<std::string> DetailKeys(const std::vector<std::pair<CellAddress, CellErrorDetail>>& details) {
  std::vector<std::string> out;
  out.reserve(details.size());
  for (const auto& [a, d] : details) {
    out.push_back(DetailKey(a, d));
  }
  std::sort(out.begin(), out.end());
  return out;
}

std::vector<std::string> FootprintKeys(const std::vector<SpillFootprint>& footprints) {
  std::vector<std::string> out;
  out.reserve(footprints.size());
  for (const SpillFootprint& f : footprints) {
    out.push_back(std::to_string(f.anchor_row) + "," + std::to_string(f.anchor_col) + ":" + std::to_string(f.rows) +
                  "x" + std::to_string(f.cols));
  }
  std::sort(out.begin(), out.end());
  return out;
}

std::vector<std::string> BlockedKeys(const std::vector<BlockedSpillFootprint>& blocked) {
  std::vector<std::string> out;
  out.reserve(blocked.size());
  for (const BlockedSpillFootprint& b : blocked) {
    out.push_back(std::to_string(b.anchor_row) + "," + std::to_string(b.anchor_col) + ":" + std::to_string(b.rows) +
                  "x" + std::to_string(b.cols) + "/" + std::to_string(static_cast<int>(b.cause)));
  }
  std::sort(out.begin(), out.end());
  return out;
}

// True when any formula of the book calls RAND, RANDBETWEEN or RANDARRAY by
// name (the `_xlfn.` prefix included). A call reached only through a defined
// name is not seen here and fails the comparison visibly instead.
bool DrawsRandomNumbers(const Workbook& wb) {
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (const CellRecord& c : Cells(wb.sheet(s))) {
      if (c.formula.empty()) {
        continue;
      }
      std::string upper = c.formula;
      std::transform(upper.begin(), upper.end(), upper.begin(),
                     [](char ch) { return (ch >= 'a' && ch <= 'z') ? static_cast<char>(ch - 'a' + 'A') : ch; });
      for (const char* fn : {"RAND(", "RANDBETWEEN(", "RANDARRAY("}) {
        for (std::size_t at = upper.find(fn); at != std::string::npos; at = upper.find(fn, at + 1U)) {
          const char before = at == 0U ? '=' : upper[at - 1U];
          const bool identifier = (before >= 'A' && before <= 'Z') || (before >= '0' && before <= '9') || before == '_';
          if (!identifier) {
            return true;
          }
        }
      }
    }
  }
  return false;
}

// Appends one line per difference between the serial and the parallel book.
void Compare(const std::string& path, const Workbook& serial, const Workbook& parallel,
             std::vector<std::string>& diffs) {
  if (serial.sheet_count() != parallel.sheet_count()) {
    diffs.push_back(path + ": sheet count differs");
    return;
  }
  for (std::size_t s = 0; s < serial.sheet_count(); ++s) {
    const Sheet& a = serial.sheet(s);
    const Sheet& b = parallel.sheet(s);
    const std::string where = path + " sheet " + std::to_string(s) + ": ";
    const std::vector<CellRecord> ca = Cells(a);
    const std::vector<CellRecord> cb = Cells(b);
    if (ca.size() != cb.size()) {
      diffs.push_back(where + "populated cells " + std::to_string(ca.size()) + " vs " + std::to_string(cb.size()));
    }
    std::size_t reported = 0;
    for (std::size_t i = 0; i < ca.size() && i < cb.size() && reported < 5U; ++i) {
      if (!(ca[i] == cb[i])) {
        diffs.push_back(where + "serial " + Describe(ca[i]) + " | parallel " + Describe(cb[i]));
        ++reported;
      }
    }
    if (DetailKeys(a.error_details()) != DetailKeys(b.error_details())) {
      diffs.push_back(where + "error details differ");
    }
    if (DetailKeys(a.spill_element_details()) != DetailKeys(b.spill_element_details())) {
      diffs.push_back(where + "spilled-element details differ");
    }
    if (FootprintKeys(a.committed_spill_footprints()) != FootprintKeys(b.committed_spill_footprints())) {
      diffs.push_back(where + "committed spill rectangles differ");
    }
    if (BlockedKeys(a.blocked_spill_footprints()) != BlockedKeys(b.blocked_spill_footprints())) {
      diffs.push_back(where + "refused spill footprints differ");
    }
  }
}

class RecalcParallelEquivalenceShards : public ::testing::TestWithParam<Shard> {};

TEST_P(RecalcParallelEquivalenceShards, SerialAndParallelAgree) {
  const date_time::CivilTime pinned{{2026, 6, 15}, {12, 34, 56}, 78};
  std::vector<std::string> diffs;
  for (const std::string& path : GetParam().files) {
    std::vector<std::uint8_t> bytes;
    ASSERT_TRUE(ReadBytes(path, bytes)) << path;
    const bool xlsb = fs::path(path).extension() == ".xlsb";
    Workbook serial = Workbook::create_empty();
    Workbook parallel = Workbook::create_empty();
    if (!Load(bytes, xlsb, serial)) {
      continue;  // a book the reader refuses has nothing to recalculate
    }
    ASSERT_TRUE(Load(bytes, xlsb, parallel)) << path;
    if (DrawsRandomNumbers(serial)) {
      std::printf("skipped (random numbers): %s\n", path.c_str());
      continue;
    }
    serial.set_pinned_now(pinned);
    parallel.set_pinned_now(pinned);
    auto rs = serial.recalc_full(eval::default_registry());
    eval::SchedulerConfig cfg;
    cfg.num_threads = kParallelThreads;
    auto rp = parallel.recalc_full_parallel(eval::default_registry(), cfg, nullptr);
    if (static_cast<bool>(rs) != static_cast<bool>(rp)) {
      diffs.push_back(path + ": status differs");
      continue;
    }
    if (!rs && rs.error().code != rp.error().code) {
      diffs.push_back(path + ": error code differs");
      continue;
    }
    Compare(path, serial, parallel, diffs);
  }
  for (const std::string& d : diffs) {
    ADD_FAILURE() << d;
  }
}

INSTANTIATE_TEST_SUITE_P(RecalcParallelEquivalence, RecalcParallelEquivalenceShards,
                         ::testing::ValuesIn(ComputeShards()),
                         [](const ::testing::TestParamInfo<Shard>& param_info) { return param_info.param.name; });

TEST(RecalcParallelEquivalenceWalk, FindsTheWholeCorpus) {
  std::size_t total = 0;
  for (const Shard& s : ComputeShards()) {
    total += s.files.size();
  }
  EXPECT_GT(total, kMinCorpusFiles);
}

}  // namespace
}  // namespace formulon
