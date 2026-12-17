// DefinedNameIndex answers what the linear scans over the defined-name list
// answer: each rule is checked against its reference scan, kept here, over a
// hand-picked corpus of case, width, kana and malformed spellings and a
// generated one. DefinedNameTable rebuilds the index after every `edit`.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <limits>
#include <random>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/builtin_names.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "sheet_name.h"

namespace formulon {
namespace {

using Scope = std::function<bool(std::int32_t)>;

DefinedName Name(std::string name, std::int32_t scope) {
  return DefinedName(std::move(name), "1", scope, false, "");
}

std::size_t RefResolve(const std::vector<DefinedName>& names, std::string_view query, const Scope& in_scope) {
  return sheet_names::resolve_by(names.size(), [&](std::size_t i, sheet_names::Fold fold) {
    return in_scope(names[i].local_sheet_id) && sheet_names::same(names[i].name, query, fold);
  });
}

Scope Only(std::int32_t id) {
  return [id](std::int32_t scope) { return scope == id; };
}
bool Book(std::int32_t scope) {
  return scope < 0;
}
bool Any(std::int32_t /*scope*/) {
  return true;
}

std::size_t RefLocalThenBook(const std::vector<DefinedName>& names, std::string_view query, std::int32_t scope) {
  if (scope >= 0) {
    if (const std::size_t local = RefResolve(names, query, Only(scope)); local != sheet_names::kNotFound) {
      return local;
    }
  }
  return RefResolve(names, query, Book);
}

std::size_t RefSelfBook(const std::vector<DefinedName>& names, std::string_view query, std::size_t sheet_count) {
  if (const std::size_t book = RefResolve(names, query, Book); book != sheet_names::kNotFound) {
    return book;
  }
  std::size_t match = sheet_names::kNotFound;
  std::int32_t match_scope = 0;
  for (const DefinedName& entry : names) {
    const std::int32_t scope = entry.local_sheet_id;
    if (scope < 0 || static_cast<std::size_t>(scope) >= sheet_count ||
        (match != sheet_names::kNotFound && scope >= match_scope)) {
      continue;
    }
    if (const std::size_t found = RefResolve(names, query, Only(scope)); found != sheet_names::kNotFound) {
      match = found;
      match_scope = scope;
    }
  }
  return match;
}

bool RefHasNarrow(const std::vector<DefinedName>& names, std::string_view query, const Scope& in_scope) {
  return std::any_of(names.begin(), names.end(), [&](const DefinedName& entry) {
    return in_scope(entry.local_sheet_id) && sheet_names::same(entry.name, query, sheet_names::Fold::kNarrow);
  });
}

bool RefCollides(const std::vector<DefinedName>& names, std::string_view query, const Scope& in_scope) {
  return std::any_of(names.begin(), names.end(), [&](const DefinedName& entry) {
    return in_scope(entry.local_sheet_id) && sheet_names::write_collides(entry.name, query);
  });
}

// The sheet-name fold alone, with no byte identity: a writer's test for a
// hidden built-in in one scope.
bool RefFoldEqual(const std::vector<DefinedName>& names, std::string_view query, std::int32_t scope) {
  return std::any_of(names.begin(), names.end(), [&](const DefinedName& entry) {
    return entry.local_sheet_id == scope && sheet_names::equal(entry.name, query);
  });
}

const std::vector<std::string>& Spellings() {
  static const std::vector<std::string> spellings = {
      "Alpha",
      "alpha",
      "ALPHA",
      "Beta",
      "\xCE\xA3\xCE\xAF\xCF\x83\xCF\x85\xCF\x86\xCE\xBF\xCF\x82",  // Σίσυφος
      "\xCF\x83\xCE\xAF\xCF\x83\xCF\x85\xCF\x86\xCE\xBF\xCF\x82",  // σίσυφος
      "\xD0\x9F\xD1\x80\xD0\xB8\xD0\xB2\xD0\xB5\xD1\x82",          // Привет
      "\xD0\xBF\xD1\x80\xD0\xB8\xD0\xB2\xD0\xB5\xD1\x82",          // привет
      "\xC3\x84rger",                                              // Ärger
      "\xC3\xA4rger",                                              // ärger
      "Arger",
      "ABC",
      "\xEF\xBC\xA1\xEF\xBC\xA2\xEF\xBC\xA3",  // full-width ABC
      "\xE3\x82\xAB\xE3\x83\x8A",              // katakana kana
      "\xE3\x81\x8B\xE3\x81\xAA",              // hiragana kana
      "\xEF\xBD\xB6\xEF\xBE\x85",              // half-width katakana kana
      "\xFF\xFE",                              // malformed
      "a\x80",                                 // malformed
      "",
      "_xlnm.Print_Area",
      "_XLNM.PRINT_AREA",
  };
  return spellings;
}

const std::vector<std::int32_t>& Scopes() {
  static const std::vector<std::int32_t> scopes = {-1, -5, 0, 1, 2, 7, std::numeric_limits<std::int32_t>::max()};
  return scopes;
}

constexpr std::size_t kSheetCount = 3;

std::vector<DefinedName> HandCorpus() {
  std::vector<DefinedName> names;
  // Every spelling in book scope and sheet 0; a narrow match placed before an
  // exact one; duplicates; wide-only ambiguity in sheet 1; odd scopes.
  for (const std::string& spelling : Spellings()) {
    names.push_back(Name(spelling, -1));
  }
  names.push_back(Name("alpha", 0));
  names.push_back(Name("Alpha", 0));
  names.push_back(Name("Alpha", 0));
  names.push_back(Name("\xE3\x82\xAB\xE3\x83\x8A", 1));
  names.push_back(Name("\xE3\x81\x8B\xE3\x81\xAA", 1));
  names.push_back(Name("ABC", 1));
  names.push_back(Name("Beta", -5));
  names.push_back(Name("\xEF\xBC\xA1\xEF\xBC\xA2\xEF\xBC\xA3", 2));
  names.push_back(Name("\xC3\xA4rger", 7));
  names.push_back(Name("\xFF\xFE", std::numeric_limits<std::int32_t>::max()));
  names.push_back(Name("Gamma", 2));
  return names;
}

std::vector<DefinedName> GeneratedCorpus(std::uint32_t seed) {
  std::mt19937 rng(seed);
  std::vector<DefinedName> names;
  const std::vector<std::string>& spellings = Spellings();
  for (int i = 0; i < 80; ++i) {
    std::string name = spellings[rng() % spellings.size()];
    if (rng() % 3 == 0) {
      name += spellings[rng() % spellings.size()];
    }
    names.push_back(Name(std::move(name), Scopes()[rng() % Scopes().size()]));
  }
  return names;
}

std::vector<std::string> Queries(const std::vector<DefinedName>& names) {
  std::vector<std::string> queries = Spellings();
  for (const DefinedName& entry : names) {
    queries.push_back(entry.name);
  }
  queries.push_back("Missing");
  queries.push_back("alphaX");
  return queries;
}

void ExpectIndexMatchesReference(const DefinedNameIndex& index, const std::vector<DefinedName>& names) {
  for (const std::string& query : Queries(names)) {
    SCOPED_TRACE(testing::Message() << "query bytes: " << testing::PrintToString(query));
    EXPECT_EQ(index.resolve(query, NameScope::book()), RefResolve(names, query, Book));
    EXPECT_EQ(index.resolve(query, NameScope::any()), RefResolve(names, query, Any));
    EXPECT_EQ(index.has_narrow(query, NameScope::book()), RefHasNarrow(names, query, Book));
    EXPECT_EQ(index.has_narrow(query, NameScope::any()), RefHasNarrow(names, query, Any));
    EXPECT_EQ(index.collides(query, NameScope::book()), RefCollides(names, query, Book));
    EXPECT_EQ(index.collides(query, NameScope::any()), RefCollides(names, query, Any));
    EXPECT_EQ(index.resolve_self_book(query, kSheetCount), RefSelfBook(names, query, kSheetCount));
    for (const std::int32_t scope : Scopes()) {
      SCOPED_TRACE(testing::Message() << "scope " << scope);
      EXPECT_EQ(index.resolve(query, NameScope::only(scope)), RefResolve(names, query, Only(scope)));
      EXPECT_EQ(index.resolve_local_then_book(query, scope), RefLocalThenBook(names, query, scope));
      EXPECT_EQ(index.has_narrow(query, NameScope::only(scope)), RefHasNarrow(names, query, Only(scope)));
      EXPECT_EQ(index.collides(query, NameScope::only(scope)), RefCollides(names, query, Only(scope)));
      EXPECT_EQ(sheet_names::valid_utf8(query) && index.has_narrow(query, NameScope::only(scope)),
                RefFoldEqual(names, query, scope));
    }
  }
}

void ExpectMatchesReference(const std::vector<DefinedName>& names) {
  ExpectIndexMatchesReference(DefinedNameIndex(names), names);
}

// Appends `names` one at a time, building the index before each append so every append updates a built index.
void ExpectAppendedIndexMatchesReference(const std::vector<DefinedName>& names) {
  DefinedNameTable table;
  for (const DefinedName& entry : names) {
    (void)table.index();
    table.append(entry);
  }
  ExpectIndexMatchesReference(table.index(), names);
}

TEST(DefinedNameIndex, HandCorpusMatchesTheLinearScans) {
  ExpectMatchesReference(HandCorpus());
}

TEST(DefinedNameIndex, GeneratedCorporaMatchTheLinearScans) {
  for (const std::uint32_t seed : {1U, 7U, 42U, 2024U}) {
    SCOPED_TRACE(testing::Message() << "seed " << seed);
    ExpectMatchesReference(GeneratedCorpus(seed));
  }
}

TEST(DefinedNameIndex, EmptyListResolvesNothing) {
  const DefinedNameIndex index(std::vector<DefinedName>{});
  EXPECT_EQ(index.resolve("Alpha", NameScope::any()), DefinedNameIndex::kNotFound);
  EXPECT_EQ(index.resolve_local_then_book("Alpha", 0), DefinedNameIndex::kNotFound);
  EXPECT_EQ(index.resolve_self_book("Alpha", kSheetCount), DefinedNameIndex::kNotFound);
  EXPECT_FALSE(index.collides("Alpha", NameScope::any()));
}

TEST(DefinedNameIndex, NegativeScopeSkipsTheLocalPass) {
  const std::vector<DefinedName> names = {Name("Rate", -5), Name("Rate", -1)};
  const DefinedNameIndex index(names);
  EXPECT_EQ(index.resolve_local_then_book("Rate", -5), 0U);
  EXPECT_EQ(index.resolve("Rate", NameScope::only(-1)), 1U);
}

TEST(DefinedNameIndex, WidthAndKanaPairsAreNotANarrowMatch) {
  const std::vector<DefinedName> names = {Name("\xE3\x82\xAB\xE3\x83\x8A", 0),
                                          Name("\xEF\xBC\xA1\xEF\xBC\xA2\xEF\xBC\xA3", 0)};
  const DefinedNameIndex index(names);
  EXPECT_FALSE(index.has_narrow("\xE3\x81\x8B\xE3\x81\xAA", NameScope::only(0)));
  EXPECT_FALSE(index.has_narrow("ABC", NameScope::only(0)));
  EXPECT_EQ(index.has_narrow("ABC", NameScope::only(0)), RefFoldEqual(names, "ABC", 0));
}

TEST(DefinedNameTable, AppendedIndexMatchesTheLinearScans) {
  ExpectAppendedIndexMatchesReference(HandCorpus());
  for (const std::uint32_t seed : {1U, 7U, 42U, 2024U}) {
    SCOPED_TRACE(testing::Message() << "seed " << seed);
    ExpectAppendedIndexMatchesReference(GeneratedCorpus(seed));
  }
}

TEST(DefinedNameTable, AppendToAnUnbuiltIndexBuildsItLater) {
  DefinedNameTable table;
  table.append(Name("Alpha", -1));
  table.append(Name("alpha", 0));
  EXPECT_EQ(table.index().resolve("ALPHA", NameScope::only(0)), 1U);
  EXPECT_EQ(table.index().resolve("ALPHA", NameScope::book()), 0U);
}

TEST(DefinedNameTable, AppendBumpsTheGeneration) {
  DefinedNameTable table;
  const std::uint64_t generation = table.generation();
  table.append(Name("Alpha", -1));
  EXPECT_NE(table.generation(), generation);
}

TEST(DefinedNameTable, AttributeWritesKeepTheIndexAndBodies) {
  DefinedNameTable table;
  table.append(DefinedName("Alpha", "1+2", -1, false, ""));
  ASSERT_EQ(table.index().resolve("alpha", NameScope::book()), 0U);
  const parser::AstNode* body = table.parsed_body(table.entries()[0], &eval::parse_name_body);
  ASSERT_NE(body, nullptr);
  const std::uint64_t generation = table.generation();
  table.set_hidden(0, true);
  table.set_comment(0, "note");
  EXPECT_EQ(table.generation(), generation);
  EXPECT_TRUE(table.entries()[0].hidden);
  EXPECT_EQ(table.entries()[0].comment, "note");
  EXPECT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body), body);
}

TEST(DefinedNameTable, AppendKeepsTheOtherBodies) {
  DefinedNameTable table;
  table.append(DefinedName("Alpha", "1+2", -1, false, ""));
  const parser::AstNode* first = table.parsed_body(table.entries()[0], &eval::parse_name_body);
  ASSERT_NE(first, nullptr);
  table.append(DefinedName("Beta", "Sheet1!$A$1", -1, false, ""));
  EXPECT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body), first);
  const parser::AstNode* second = table.parsed_body(table.entries()[1], &eval::parse_name_body);
  ASSERT_NE(second, nullptr);
  EXPECT_EQ(second->kind(), parser::NodeKind::Ref);
}

TEST(DefinedNameTable, AppendInsideABodyReadScopeIsRefused) {
  DefinedNameTable table;
  table.append(DefinedName("Alpha", "1+2", -1, false, ""));
  ASSERT_NE(table.parsed_body(table.entries()[0], &eval::parse_name_body), nullptr);
  EXPECT_DEBUG_DEATH(
      {
        const DefinedNameTable::BodyReadScope reading(table);
        table.append(DefinedName("Beta", "3", -1, false, ""));
      },
      "");
}

TEST(DefinedNameTable, EditInvalidatesTheIndex) {
  DefinedNameTable table;
  table.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Alpha", -1)); });
  ASSERT_EQ(table.index().resolve("alpha", NameScope::book()), 0U);

  table.edit([](std::vector<DefinedName>& names) { names[0].name = "Beta"; });
  EXPECT_EQ(table.index().resolve("alpha", NameScope::book()), DefinedNameIndex::kNotFound);
  EXPECT_EQ(table.index().resolve("beta", NameScope::book()), 0U);

  table.edit([](std::vector<DefinedName>& names) { names[0].local_sheet_id = 1; });
  EXPECT_EQ(table.index().resolve("beta", NameScope::book()), DefinedNameIndex::kNotFound);
  EXPECT_EQ(table.index().resolve("beta", NameScope::only(1)), 0U);

  table.edit([](std::vector<DefinedName>& names) { names.insert(names.begin(), Name("Beta", 1)); });
  EXPECT_EQ(table.index().resolve("beta", NameScope::only(1)), 0U);

  table.edit([](std::vector<DefinedName>& names) { names.erase(names.begin()); });
  EXPECT_EQ(table.size(), 1U);
  EXPECT_EQ(table.index().resolve("beta", NameScope::only(1)), 0U);
}

TEST(DefinedNameTable, LookupInsideEditSeesTheEditedList) {
  DefinedNameTable table;
  table.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Alpha", -1)); });
  ASSERT_EQ(table.index().resolve("Alpha", NameScope::book()), 0U);
  table.edit([&table](std::vector<DefinedName>& names) {
    names.insert(names.begin(), Name("Alpha", -1));
    EXPECT_EQ(table.index().resolve("Alpha", NameScope::book()), 0U);
    names.erase(names.begin());
  });
  EXPECT_EQ(table.index().resolve("Alpha", NameScope::book()), 0U);
}

TEST(DefinedNameTable, FormulaWriteKeepsTheIndex) {
  DefinedNameTable table;
  table.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Alpha", -1)); });
  const DefinedNameIndex* built = &table.index();
  const std::uint64_t generation = table.generation();
  table.formula(0) = "Sheet1!$A$1";
  EXPECT_EQ(table.generation(), generation);
  EXPECT_EQ(&table.index(), built);
  EXPECT_EQ(table.entries()[0].formula, "Sheet1!$A$1");
}

TEST(DefinedNameTable, CopyCarriesTheEntriesWithAFreshIndex) {
  DefinedNameTable source;
  source.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Alpha", 0)); });
  ASSERT_EQ(source.index().resolve("alpha", NameScope::only(0)), 0U);

  DefinedNameTable copy(source);
  EXPECT_EQ(copy.size(), 1U);
  EXPECT_NE(&copy.index(), &source.index());
  EXPECT_EQ(copy.index().resolve("alpha", NameScope::only(0)), 0U);

  copy.edit([](std::vector<DefinedName>& names) { names[0].name = "Beta"; });
  EXPECT_EQ(source.index().resolve("alpha", NameScope::only(0)), 0U);
  EXPECT_EQ(copy.index().resolve("alpha", NameScope::only(0)), DefinedNameIndex::kNotFound);

  DefinedNameTable assigned;
  assigned.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Gamma", -1)); });
  ASSERT_EQ(assigned.index().resolve("gamma", NameScope::book()), 0U);
  assigned = source;
  EXPECT_EQ(assigned.index().resolve("gamma", NameScope::book()), DefinedNameIndex::kNotFound);
  EXPECT_EQ(assigned.index().resolve("alpha", NameScope::only(0)), 0U);
}

TEST(DefinedNameTable, MoveLeavesTheSourceEmpty) {
  DefinedNameTable source;
  source.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Alpha", -1)); });
  ASSERT_EQ(source.index().resolve("alpha", NameScope::book()), 0U);

  DefinedNameTable moved(std::move(source));
  EXPECT_EQ(moved.index().resolve("alpha", NameScope::book()), 0U);
  // NOLINTNEXTLINE(bugprone-use-after-move): the moved-from state is the contract under test.
  EXPECT_EQ(source.size(), 0U);
  EXPECT_EQ(source.index().resolve("alpha", NameScope::book()), DefinedNameIndex::kNotFound);

  DefinedNameTable target;
  target.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Gamma", -1)); });
  ASSERT_EQ(target.index().resolve("gamma", NameScope::book()), 0U);
  target = std::move(moved);
  EXPECT_EQ(target.index().resolve("gamma", NameScope::book()), DefinedNameIndex::kNotFound);
  EXPECT_EQ(target.index().resolve("alpha", NameScope::book()), 0U);
  // NOLINTNEXTLINE(bugprone-use-after-move): the moved-from state is the contract under test.
  EXPECT_EQ(moved.index().resolve("alpha", NameScope::book()), DefinedNameIndex::kNotFound);
}

TEST(DefinedNameTable, ParsedBodyFollowsTheText) {
  DefinedNameTable table;
  table.edit([](std::vector<DefinedName>& names) { names.push_back(Name("Alpha", -1)); });
  table.formula(0) = "=Sheet1!$A$1";
  const parser::AstNode* first = table.parsed_body(table.entries()[0], &eval::parse_name_body);
  ASSERT_NE(first, nullptr);
  EXPECT_EQ(first->kind(), parser::NodeKind::Ref);
  EXPECT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body), first);

  table.formula(0) = "1+2";
  const parser::AstNode* sum = table.parsed_body(table.entries()[0], &eval::parse_name_body);
  ASSERT_NE(sum, nullptr);
  EXPECT_EQ(sum->kind(), parser::NodeKind::BinaryOp);
  table.formula(0) = "1+";
  EXPECT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body), nullptr);
  table.formula(0) = "=";
  EXPECT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body), nullptr);
}

TEST(DefinedNameTable, ParsedBodyFollowsAnEdit) {
  DefinedNameTable table;
  table.edit([](std::vector<DefinedName>& names) {
    names.emplace_back("Alpha", "1+2", -1, false, "");
    names.emplace_back("Beta", "Sheet1!$A$1", -1, false, "");
  });
  ASSERT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body)->kind(), parser::NodeKind::BinaryOp);
  table.edit([](std::vector<DefinedName>& names) { names.erase(names.begin()); });
  EXPECT_EQ(table.parsed_body(table.entries()[0], &eval::parse_name_body)->kind(), parser::NodeKind::Ref);
}

TEST(DefinedNameTable, WriteInsideABodyReadScopeIsRefused) {
  DefinedNameTable table;
  table.edit([](std::vector<DefinedName>& names) { names.emplace_back("Alpha", "1+2", -1, false, ""); });
  ASSERT_NE(table.parsed_body(table.entries()[0], &eval::parse_name_body), nullptr);
  EXPECT_DEBUG_DEATH(
      {
        const DefinedNameTable::BodyReadScope reading(table);
        table.formula(0) = "3";
      },
      "");
  EXPECT_DEBUG_DEATH(
      {
        const DefinedNameTable::BodyReadScope reading(table);
        table.edit([](std::vector<DefinedName>& names) { names.clear(); });
      },
      "");
}

}  // namespace
}  // namespace formulon
