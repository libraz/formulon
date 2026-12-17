// Threads that resolve against a cold DefinedNameTable race only to build its
// index or a parsed body: each gets the answer a serial lookup gives, and every
// thread reads the one tree kept per body.

#include <cstddef>
#include <cstdint>
#include <string>
#include <thread>
#include <vector>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/builtin_names.h"
#include "gtest/gtest.h"
#include "parser/ast.h"

namespace formulon {
namespace {

constexpr std::size_t kThreads = 8;
constexpr int kNames = 64;

std::vector<std::string> QueryList() {
  std::vector<std::string> queries;
  for (int i = 0; i < kNames; ++i) {
    queries.push_back("name" + std::to_string(i));
    queries.push_back("NAME" + std::to_string(i));
  }
  queries.push_back("missing");
  return queries;
}

void Fill(DefinedNameTable& table) {
  table.edit([](std::vector<DefinedName>& names) {
    for (int i = 0; i < kNames; ++i) {
      names.emplace_back("Name" + std::to_string(i), "1", i % 3 == 0 ? -1 : i % 4, false, "");
    }
  });
}

std::vector<std::size_t> ResolveAll(const DefinedNameTable& table, const std::vector<std::string>& queries) {
  std::vector<std::size_t> found;
  for (const std::string& query : queries) {
    for (std::int32_t scope = -1; scope < 4; ++scope) {
      found.push_back(table.index().resolve_local_then_book(query, scope));
    }
  }
  return found;
}

TEST(DefinedNameIndexParallel, ColdIndexBuildsOnceForRacingReaders) {
  const std::vector<std::string> queries = QueryList();
  DefinedNameTable serial;
  Fill(serial);
  const std::vector<std::size_t> expected = ResolveAll(serial, queries);

  for (int round = 0; round < 4; ++round) {
    DefinedNameTable table;
    Fill(table);
    std::vector<std::vector<std::size_t>> results(kThreads);
    std::vector<std::thread> threads;
    threads.reserve(kThreads);
    for (std::size_t t = 0; t < kThreads; ++t) {
      threads.emplace_back([&table, &queries, &results, t] { results[t] = ResolveAll(table, queries); });
    }
    for (std::thread& thread : threads) {
      thread.join();
    }
    for (std::size_t t = 0; t < kThreads; ++t) {
      EXPECT_EQ(results[t], expected) << "thread " << t << " round " << round;
    }
  }
}

std::vector<const parser::AstNode*> ParseAll(const DefinedNameTable& table) {
  std::vector<const parser::AstNode*> roots;
  for (const DefinedName& entry : table.entries()) {
    roots.push_back(table.parsed_body(entry, &eval::parse_name_body));
  }
  return roots;
}

TEST(DefinedNameIndexParallel, ColdBodiesParseOnceForRacingReaders) {
  for (int round = 0; round < 4; ++round) {
    DefinedNameTable table;
    table.edit([](std::vector<DefinedName>& names) {
      for (int i = 0; i < kNames; ++i) {
        names.emplace_back("Name" + std::to_string(i), "Sheet1!$A$" + std::to_string(i + 1) + "*2", -1, false, "");
      }
    });
    std::vector<std::vector<const parser::AstNode*>> results(kThreads);
    std::vector<std::thread> threads;
    threads.reserve(kThreads);
    for (std::size_t t = 0; t < kThreads; ++t) {
      threads.emplace_back([&table, &results, t] { results[t] = ParseAll(table); });
    }
    for (std::thread& thread : threads) {
      thread.join();
    }
    const std::vector<const parser::AstNode*> kept = ParseAll(table);
    for (std::size_t t = 0; t < kThreads; ++t) {
      EXPECT_EQ(results[t], kept) << "thread " << t << " round " << round;
    }
    for (const parser::AstNode* root : kept) {
      ASSERT_NE(root, nullptr);
      EXPECT_EQ(root->kind(), parser::NodeKind::BinaryOp);
    }
  }
}

// Appends carry the built index and the published bodies forward; readers that start after them see the
// serial answers and the bodies parsed before the appends.
TEST(DefinedNameIndexParallel, ReadersAfterAppendsSeeTheCarriedState) {
  const std::vector<std::string> queries = QueryList();
  DefinedNameTable serial;
  Fill(serial);
  const std::vector<std::size_t> expected = ResolveAll(serial, queries);

  for (int round = 0; round < 4; ++round) {
    DefinedNameTable table;
    std::vector<const parser::AstNode*> early;
    for (int i = 0; i < kNames; ++i) {
      table.append(DefinedName("Name" + std::to_string(i), "1", i % 3 == 0 ? -1 : i % 4, false, ""));
      (void)table.index();
      if (i < kNames / 2) {
        early.push_back(table.parsed_body(table.entries().back(), &eval::parse_name_body));
      }
    }
    std::vector<std::vector<std::size_t>> found(kThreads);
    std::vector<std::vector<const parser::AstNode*>> roots(kThreads);
    std::vector<std::thread> threads;
    threads.reserve(kThreads);
    for (std::size_t t = 0; t < kThreads; ++t) {
      threads.emplace_back([&table, &queries, &found, &roots, t] {
        found[t] = ResolveAll(table, queries);
        roots[t] = ParseAll(table);
      });
    }
    for (std::thread& thread : threads) {
      thread.join();
    }
    for (std::size_t t = 0; t < kThreads; ++t) {
      EXPECT_EQ(found[t], expected) << "thread " << t << " round " << round;
      EXPECT_EQ(roots[t], roots[0]) << "thread " << t << " round " << round;
      for (std::size_t i = 0; i < early.size(); ++i) {
        EXPECT_EQ(roots[t][i], early[i]) << "thread " << t << " entry " << i;
      }
    }
  }
}

}  // namespace
}  // namespace formulon
