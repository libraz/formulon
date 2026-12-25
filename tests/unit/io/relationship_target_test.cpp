//
// Unit tests for `formulon::io::TargetRelativeToPart`, the Target a writer
// names one package part by from the rels of another.

#include <cstddef>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/relationship_writer.h"

namespace formulon::io {
namespace {

// An independent segment walk: `../` per directory of `from_dir` below the
// common directory prefix, then the rest of `to`.
std::string SegmentWalk(std::string_view from_dir, std::string_view to) {
  const auto split = [](std::string_view path) {
    std::vector<std::string_view> out;
    while (!path.empty()) {
      const std::size_t slash = path.find('/');
      out.push_back(path.substr(0, slash));
      path = slash == std::string_view::npos ? std::string_view() : path.substr(slash + 1);
    }
    return out;
  };
  const std::vector<std::string_view> base = split(from_dir);
  const std::vector<std::string_view> dest = split(to);
  std::size_t common = 0;
  while (common < base.size() && common + 1 < dest.size() && base[common] == dest[common]) {
    ++common;
  }
  std::string out;
  for (std::size_t i = common; i < base.size(); ++i) {
    out += "../";
  }
  for (std::size_t i = common; i < dest.size(); ++i) {
    out.append(dest[i]);
    if (i + 1 < dest.size()) {
      out += '/';
    }
  }
  return out;
}

// Every directory of up to three segments, the root included. One name is a
// prefix of another (`drawing`, `drawings`, `drawingsX`), where a character
// walk and a segment walk would part ways.
std::vector<std::string> Directories() {
  const std::vector<std::string> names = {"xl", "drawings", "drawingsX", "drawing", "media", "a"};
  std::vector<std::string> dirs = {""};
  std::size_t level_begin = 0;
  for (int depth = 0; depth < 3; ++depth) {
    const std::size_t level_end = dirs.size();
    for (std::size_t i = level_begin; i < level_end; ++i) {
      for (const std::string& name : names) {
        dirs.push_back(dirs[i].empty() ? name : dirs[i] + "/" + name);
      }
    }
    level_begin = level_end;
  }
  return dirs;
}

std::string In(const std::string& dir, const char* name) {
  return dir.empty() ? std::string(name) : dir + "/" + name;
}

TEST(TargetRelativeToPart, NamesTheTargetFromTheSourcePartsDirectory) {
  EXPECT_EQ(TargetRelativeToPart("xl/drawings/drawing1.xml", "xl/media/image1.png"), "../media/image1.png");
  EXPECT_EQ(TargetRelativeToPart("xl/drawings/drawing1.xml", "xl/drawings/drawing2.xml"), "drawing2.xml");
  EXPECT_EQ(TargetRelativeToPart("xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml"), "../drawings/drawing1.xml");
  EXPECT_EQ(TargetRelativeToPart("xl/drawings/drawing1.xml", "xl/drawingsX/a.xml"), "../drawingsX/a.xml");
  EXPECT_EQ(TargetRelativeToPart("drawing1.xml", "xl/media/image1.png"), "xl/media/image1.png");
  EXPECT_EQ(TargetRelativeToPart("xl/drawings/drawing1.xml", "image1.png"), "../../image1.png");
}

// Over every source and target pair of generated paths, root-level parts on
// both sides: the Target equals the segment walk and resolves back to the
// target without climbing above the package root.
TEST(TargetRelativeToPart, AgreesWithASegmentWalkAndResolvesBackOverGeneratedPaths) {
  const std::vector<std::string> dirs = Directories();
  ASSERT_EQ(dirs.size(), 259U);
  std::vector<std::string> targets;
  for (const std::string& dir : dirs) {
    targets.push_back(In(dir, "f.xml"));
    targets.push_back(In(dir, "drawings"));
  }
  std::size_t checked = 0;
  for (const std::string& from_dir : dirs) {
    const std::string from = In(from_dir, "p.xml");
    for (const std::string& to : targets) {
      const std::string target = TargetRelativeToPart(from, to);
      ASSERT_EQ(target, SegmentWalk(from_dir, to)) << from << " -> " << to;
      auto resolved = ooxml::resolve_relative_path(ooxml::dir_of(from), target);
      ASSERT_TRUE(static_cast<bool>(resolved)) << from << " -> " << to << " as " << target;
      ASSERT_EQ(resolved.value(), to) << from << " -> " << to << " as " << target;
      ++checked;
    }
  }
  EXPECT_EQ(checked, dirs.size() * targets.size());
}

}  // namespace
}  // namespace formulon::io
