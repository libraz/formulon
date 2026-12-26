//
// Unit tests for `pivot_cache_records_fingerprint`: two caches fingerprint alike exactly when
// `write_pivot_cache_records` writes them alike.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <limits>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/pivot_cache_writer.h"
#include "pivot/pivot_cache.h"
#include "value.h"

namespace formulon::io {
namespace {

// Field order of the base record: one cell per element class the writer distinguishes.
enum Col : std::size_t {
  kIndexInt,
  kIndexText,
  kIndexBare,
  kDate,
  kText,
  kText2,
  kNumber,
  kBool,
  kError,
  kImplicitIndex,  // after every flagged index, so the per-cell flags stop before it
  kBlank,          // last, so dropping it leaves a missing trailing cell
  kColCount,
};

Value Text(pivot::PivotCache& cache, std::string s) {
  cache.mutable_text_storage().push_back(std::move(s));
  return Value::text(cache.mutable_text_storage().back());
}

pivot::PivotCacheRecord& Rec(pivot::PivotCache& cache) {
  return cache.mutable_records()[0];
}

pivot::PivotCache BaseCache() {
  pivot::PivotCache cache;
  for (std::size_t i = 0; i < kColCount; ++i) {
    pivot::PivotCacheField field;
    field.name = "F" + std::to_string(i);
    cache.mutable_fields().push_back(std::move(field));
  }
  cache.mutable_fields()[kImplicitIndex].shared_items.push_back(Value::number(1.0));
  pivot::PivotCacheRecord record;
  record.cells.assign(kColCount, Value::blank());
  record.cell_is_index.assign(kImplicitIndex, false);
  record.cell_is_date.assign(kColCount, false);
  record.cells[kIndexInt] = Value::number(2.0);
  record.cell_is_index[kIndexInt] = true;
  record.cells[kIndexText] = Value::number(7.0);
  record.cell_is_index[kIndexText] = true;
  record.index_texts.push_back({kIndexText, std::string("07"), 7U});
  record.cells[kIndexBare] = Value::blank();
  record.cell_is_index[kIndexBare] = true;
  record.index_texts.push_back({kIndexBare, std::nullopt, std::nullopt});
  record.cells[kDate] = Value::number(45000.25);
  record.cell_is_date[kDate] = true;
  record.cells[kText] = Text(cache, "ab");
  record.cells[kText2] = Text(cache, "c");
  record.cells[kNumber] = Value::number(1.5);
  record.cells[kBool] = Value::boolean(true);
  record.cells[kError] = Value::error(ErrorCode::Div0);
  record.cells[kBlank] = Value::blank();
  // Past the per-cell flags, a number in a field with shared items is an index.
  record.cells[kImplicitIndex] = Value::number(0.0);
  cache.mutable_records().push_back(std::move(record));
  return cache;
}

struct Variant {
  const char* name;
  std::function<void(pivot::PivotCache&)> edit;
  // Whether the edit changes the written XML; the test checks this premise before the fingerprint.
  bool changes_xml;
};

std::vector<Variant> Variants() {
  return {
      {"index int", [](pivot::PivotCache& c) { Rec(c).cells[kIndexInt] = Value::number(3.0); }, true},
      {"index int fraction clamps", [](pivot::PivotCache& c) { Rec(c).cells[kIndexInt] = Value::number(2.75); }, false},
      {"implicit index", [](pivot::PivotCache& c) { Rec(c).cells[kImplicitIndex] = Value::number(1.0); }, true},
      {"index spelling", [](pivot::PivotCache& c) { Rec(c).index_texts[0].text = "7"; }, true},
      {"index spelling dropped by edit", [](pivot::PivotCache& c) { Rec(c).cells[kIndexText] = Value::number(8.0); },
       true},
      {"bare index gains text", [](pivot::PivotCache& c) { Rec(c).index_texts[1].text = std::string(); }, true},
      {"date", [](pivot::PivotCache& c) { Rec(c).cells[kDate] = Value::number(45001.25); }, true},
      {"negative number", [](pivot::PivotCache& c) { Rec(c).cells[kNumber] = Value::number(-1.0); }, true},
      {"text", [](pivot::PivotCache& c) { Rec(c).cells[kText] = Text(c, "ax"); }, true},
      {"text boundary",
       [](pivot::PivotCache& c) {
         Rec(c).cells[kText] = Text(c, "a");
         Rec(c).cells[kText2] = Text(c, "bc");
       },
       true},
      {"number", [](pivot::PivotCache& c) { Rec(c).cells[kNumber] = Value::number(1.25); }, true},
      {"number last bit", [](pivot::PivotCache& c) { Rec(c).cells[kNumber] = Value::number(std::nextafter(1.5, 2.0)); },
       true},
      {"bool", [](pivot::PivotCache& c) { Rec(c).cells[kBool] = Value::boolean(false); }, true},
      {"error", [](pivot::PivotCache& c) { Rec(c).cells[kError] = Value::error(ErrorCode::Value); }, true},
      {"blank to number", [](pivot::PivotCache& c) { Rec(c).cells[kBlank] = Value::number(0.0); }, true},
      {"trailing blank to missing", [](pivot::PivotCache& c) { Rec(c).cells.resize(kBlank, Value::blank()); }, false},
      {"derived field", [](pivot::PivotCache& c) { c.mutable_fields()[kBool].is_database_field = false; }, true},
      {"second record", [](pivot::PivotCache& c) { c.mutable_records().push_back(c.records()[0]); }, true},
      {"unread records part", [](pivot::PivotCache& c) { c.set_unread_records_xml("<pivotCacheRecords/>"); }, true},
  };
}

std::uint64_t Fp(const pivot::PivotCache& cache) {
  return pivot_cache_records_fingerprint(cache);
}

TEST(PivotCacheRecordsFingerprint, ChangesExactlyWhenTheWrittenRecordsChange) {
  const eval::ScopedEvalProfile scope(default_excel_profile());
  const pivot::PivotCache base = BaseCache();
  const std::string base_xml = write_pivot_cache_records(base);
  std::vector<std::string> xmls{base_xml};
  std::vector<std::uint64_t> fps{Fp(base)};
  for (const Variant& v : Variants()) {
    pivot::PivotCache cache = BaseCache();
    v.edit(cache);
    const std::string xml = write_pivot_cache_records(cache);
    ASSERT_EQ(xml != base_xml, v.changes_xml) << v.name << "\n" << base_xml << "\n" << xml;
    EXPECT_EQ(Fp(cache) != Fp(base), v.changes_xml) << v.name;
    xmls.push_back(xml);
    fps.push_back(Fp(cache));
  }
  for (std::size_t a = 0; a < xmls.size(); ++a) {
    for (std::size_t b = a + 1; b < xmls.size(); ++b) {
      EXPECT_EQ(fps[a] == fps[b], xmls[a] == xmls[b]) << a << " vs " << b;
    }
  }
}

TEST(PivotCacheRecordsFingerprint, ValuesSpelledAlikeFingerprintAlike) {
  const eval::ScopedEvalProfile scope(default_excel_profile());
  const double tiny = std::numeric_limits<double>::denorm_min();
  const std::vector<std::function<void(pivot::PivotCache&)>> same_as_zero = {
      [](pivot::PivotCache& c) { Rec(c).cells[kNumber] = Value::number(-0.0); },
      [tiny](pivot::PivotCache& c) { Rec(c).cells[kNumber] = Value::number(tiny); },
      [tiny](pivot::PivotCache& c) { Rec(c).cells[kNumber] = Value::number(-tiny); },
  };
  pivot::PivotCache zero = BaseCache();
  Rec(zero).cells[kNumber] = Value::number(0.0);
  for (const auto& edit : same_as_zero) {
    pivot::PivotCache cache = BaseCache();
    edit(cache);
    ASSERT_EQ(write_pivot_cache_records(cache), write_pivot_cache_records(zero));
    EXPECT_EQ(Fp(cache), Fp(zero));
  }

  // A date flag on a serial outside the valid range writes the plain number.
  pivot::PivotCache flagged = BaseCache();
  Rec(flagged).cells[kNumber] = Value::number(-1.0);
  Rec(flagged).cell_is_date[kNumber] = true;
  pivot::PivotCache plain = BaseCache();
  Rec(plain).cells[kNumber] = Value::number(-1.0);
  ASSERT_EQ(write_pivot_cache_records(flagged), write_pivot_cache_records(plain));
  EXPECT_EQ(Fp(flagged), Fp(plain));

  // Serials that differ below the written date resolution.
  pivot::PivotCache later = BaseCache();
  Rec(later).cells[kDate] = Value::number(45000.25 + 1e-9);
  ASSERT_EQ(write_pivot_cache_records(later), write_pivot_cache_records(BaseCache()));
  EXPECT_EQ(Fp(later), Fp(BaseCache()));

  // Database arity with no record: the written part is the same.
  pivot::PivotCache empty = BaseCache();
  empty.mutable_records().clear();
  pivot::PivotCache empty_derived = BaseCache();
  empty_derived.mutable_records().clear();
  empty_derived.mutable_fields()[kText].is_database_field = false;
  ASSERT_EQ(write_pivot_cache_records(empty), write_pivot_cache_records(empty_derived));
  EXPECT_EQ(Fp(empty), Fp(empty_derived));
}

// A hand-built index past `<x v>`'s unsigned 32-bit range writes the top of that range, and a negative one zero.
TEST(PivotCacheRecordsFingerprint, AnIndexOutsideTheUnsignedRangeWritesTheNearestBound) {
  const eval::ScopedEvalProfile scope(default_excel_profile());
  pivot::PivotCache high = BaseCache();
  Rec(high).cells[kIndexInt] = Value::number(1e20);
  pivot::PivotCache top = BaseCache();
  Rec(top).cells[kIndexInt] = Value::number(4294967295.0);
  const std::string high_xml = write_pivot_cache_records(high);
  EXPECT_NE(high_xml.find("<x v=\"4294967295\"/>"), std::string::npos) << high_xml;
  EXPECT_EQ(high_xml, write_pivot_cache_records(top));
  EXPECT_EQ(Fp(high), Fp(top));

  pivot::PivotCache low = BaseCache();
  Rec(low).cells[kIndexInt] = Value::number(-1e20);
  pivot::PivotCache zero = BaseCache();
  Rec(zero).cells[kIndexInt] = Value::number(0.0);
  EXPECT_EQ(write_pivot_cache_records(low), write_pivot_cache_records(zero));
  EXPECT_EQ(Fp(low), Fp(zero));
}

}  // namespace
}  // namespace formulon::io
