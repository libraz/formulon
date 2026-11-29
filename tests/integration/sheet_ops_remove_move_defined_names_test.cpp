// Structural workbook mutation tests grouped by public surface.
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "sheet_ops_test_support.h"

namespace formulon {
namespace {
using namespace sheet_ops_test;

void ExpectBookViewIndices(const Workbook& wb, const std::vector<std::pair<unsigned, unsigned>>& expected) {
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(wb.book_views_xml().c_str()));
  std::size_t index = 0U;
  for (pugi::xml_node view : doc.child("bookViews").children("workbookView")) {
    ASSERT_LT(index, expected.size());
    EXPECT_EQ(view.attribute("activeTab").as_uint(), expected[index].first) << index;
    EXPECT_EQ(view.attribute("firstSheet").as_uint(), expected[index].second) << index;
    ++index;
  }
  EXPECT_EQ(index, expected.size());
}

TEST(WorkbookSheetOps, RemoveRemapsEveryBookViewAndPreservesOtherMetadata) {
  Workbook wb = ThreeSheetWorkbook();
  wb.set_book_views_xml(
      "<bookViews xmlns:xr=\"urn:test\">"
      "<workbookView activeTab=\"2\" firstSheet=\"1\" xr:uid=\"keep\">"
      "<extLst><!--keep-comment--><?keep instruction?>"
      "<ext uri=\"extension\"><xr:extra value=\"unchanged\"/></ext></extLst>"
      "</workbookView><workbookView activeTab=\"1\" firstSheet=\"2\" windowWidth=\"640\"/>"
      "</bookViews>");
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(0U)));
  ExpectBookViewIndices(wb, {{1U, 0U}, {0U, 1U}});
  pugi::xml_document doc;
  ASSERT_TRUE(doc.load_string(wb.book_views_xml().c_str()));
  const auto root = doc.child("bookViews");
  const auto first = root.child("workbookView");
  EXPECT_STREQ(root.attribute("xmlns:xr").value(), "urn:test");
  EXPECT_STREQ(first.attribute("xr:uid").value(), "keep");
  EXPECT_STREQ(first.child("extLst").child("ext").child("xr:extra").attribute("value").value(), "unchanged");
  EXPECT_EQ(first.next_sibling("workbookView").attribute("windowWidth").as_uint(), 640U);
  EXPECT_NE(wb.book_views_xml().find("<!--keep-comment-->"), std::string::npos);
  EXPECT_NE(wb.book_views_xml().find("<?keep instruction?>"), std::string::npos);
}

TEST(WorkbookSheetOps, RemoveSelectedLastSheetKeepsBookViewsInBoundsAfterRoundTrip) {
  Workbook wb = ThreeSheetWorkbook();
  wb.set_book_views_xml("<bookViews><workbookView activeTab=\"2\" firstSheet=\"2\"/></bookViews>");
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2U)));
  ExpectBookViewIndices(wb, {{1U, 1U}});
  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved));
  auto loaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  ExpectBookViewIndices(loaded.value().workbook, {{1U, 1U}});
}

TEST(WorkbookSheetOps, MoveBookViewsFollowTheirSheetsInBothDirections) {
  for (bool forward : {true, false}) {
    SCOPED_TRACE(forward);
    Workbook wb = ThreeSheetWorkbook();
    wb.set_book_views_xml(
        "<bookViews><workbookView activeTab=\"0\" firstSheet=\"0\"/>"
        "<workbookView activeTab=\"1\" firstSheet=\"1\"/>"
        "<workbookView activeTab=\"2\" firstSheet=\"2\"/></bookViews>");
    ASSERT_TRUE(static_cast<bool>(wb.move_sheet(forward ? 0U : 2U, forward ? 2U : 0U)));
    if (forward) {
      ExpectBookViewIndices(wb, {{2U, 2U}, {0U, 0U}, {1U, 1U}});
    } else {
      ExpectBookViewIndices(wb, {{1U, 1U}, {2U, 2U}, {0U, 0U}});
    }
  }
}

TEST(WorkbookSheetOps, MoveMaterializesImplicitFirstSheetBookViewIndices) {
  Workbook wb = ThreeSheetWorkbook();
  wb.set_book_views_xml("<bookViews><workbookView windowWidth=\"640\"/></bookViews>");
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 2U)));
  ExpectBookViewIndices(wb, {{2U, 2U}});
}

TEST(WorkbookSheetOps, UnaffectedBookViewsRemainByteIdentical) {
  Workbook wb = ThreeSheetWorkbook();
  const std::string xml = "<bookViews>\n  <workbookView activeTab='0' firstSheet='0' />\n</bookViews>";
  wb.set_book_views_xml(xml);
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2U)));
  EXPECT_EQ(wb.book_views_xml(), xml);
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 0U)));
  EXPECT_EQ(wb.book_views_xml(), xml);
  ASSERT_FALSE(static_cast<bool>(wb.move_sheet(0U, 9U)));
  EXPECT_EQ(wb.book_views_xml(), xml);
}

TEST(WorkbookSheetOps, UnparseableAndUnresolvedBookViewsRemainUnchanged) {
  for (const std::string xml : {"<bookViews><workbookView activeTab=\"999\" firstSheet=\"bad\"/></bookViews>",
                                "<bookViews><workbookView activeTab=\"-1\" firstSheet=\"4294967296\"/></bookViews>",
                                "<bookViews><workbookView", "<extLst><workbookView activeTab=\"0\"/></extLst>", ""}) {
    SCOPED_TRACE(xml);
    Workbook wb = ThreeSheetWorkbook();
    wb.set_book_views_xml(xml);
    ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 2U)));
    EXPECT_EQ(wb.book_views_xml(), xml);
  }
}

TEST(WorkbookSheetOps, SheetMovePreservesRawWorksheetMetadata) {
  Workbook wb = ThreeSheetWorkbook();
  SetMoveSensitiveMetadata(wb.sheet(0), "alpha");
  SetMoveSensitiveMetadata(wb.sheet(1), "beta");
  SetMoveSensitiveMetadata(wb.sheet(2), "gamma");

  // Appending enough sheets guarantees a vector reallocation. Then erase and
  // move exercise move assignment and move construction respectively.
  for (std::uint32_t i = 0; i < 32U; ++i) {
    wb.add_sheet("Extra" + std::to_string(i));
  }
  ExpectMoveSensitiveMetadata(wb.sheet(0), "alpha");
  ExpectMoveSensitiveMetadata(wb.sheet(1), "beta");
  ExpectMoveSensitiveMetadata(wb.sheet(2), "gamma");

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));
  ExpectMoveSensitiveMetadata(wb.sheet(0), "alpha");
  ExpectMoveSensitiveMetadata(wb.sheet(1), "gamma");

  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(1, 0)));
  ExpectMoveSensitiveMetadata(wb.sheet(0), "gamma");
  ExpectMoveSensitiveMetadata(wb.sheet(1), "alpha");
}

TEST(WorkbookSheetOps, RemoveDropsSheet) {
  Workbook wb = ThreeSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));
  ASSERT_EQ(wb.sheet_count(), 2U);
  EXPECT_EQ(wb.sheet(0).name(), "Alpha");
  EXPECT_EQ(wb.sheet(1).name(), "Gamma");
}

// Excel keeps a cache whose source sheet goes, with the source as written.
TEST(WorkbookSheetOps, RemoveKeepsPivotCacheWhoseWorksheetSourceWasRemoved) {
  Workbook wb = ThreeSheetWorkbook();
  auto removed_source_cache = std::make_unique<pivot::PivotCache>();
  removed_source_cache->set_cache_id(1U);
  removed_source_cache->mutable_worksheet_source() = {true, "$A$1:$B$10", "Beta", ""};
  wb.add_pivot_cache(std::move(removed_source_cache));

  auto surviving_source_cache = std::make_unique<pivot::PivotCache>();
  surviving_source_cache->set_cache_id(2U);
  surviving_source_cache->mutable_worksheet_source() = {true, "$A$1:$B$10", "Gamma", ""};
  wb.add_pivot_cache(std::move(surviving_source_cache));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1U)));  // Beta
  ASSERT_EQ(wb.pivot_caches().size(), 2U);
  EXPECT_EQ(wb.pivot_caches()[0]->cache_id(), 1U);
  EXPECT_EQ(wb.pivot_caches()[0]->worksheet_source().sheet, "Beta");
  EXPECT_EQ(wb.pivot_caches()[0]->worksheet_source().ref, "$A$1:$B$10");
  EXPECT_EQ(wb.pivot_caches()[1]->cache_id(), 2U);
  EXPECT_EQ(wb.pivot_caches()[1]->worksheet_source().sheet, "Gamma");
}

TEST(WorkbookSheetOps, SheetOperationsKeepTablesAttachedToTheirOwningSheet) {
  Workbook wb = ThreeSheetWorkbook();
  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.display_name = "Table1";
  table.sheet_index = 2;  // Gamma
  table.ref = "A1:B2";
  wb.set_tables({table});

  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(2, 0)));
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.sheet(wb.tables()[0].sheet_index).name(), "Gamma");

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));  // remove Alpha
  ASSERT_EQ(wb.tables().size(), 1U);
  EXPECT_EQ(wb.sheet(wb.tables()[0].sheet_index).name(), "Gamma");

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(0)));  // remove Gamma
  EXPECT_TRUE(wb.tables().empty());
}

TEST(WorkbookSheetOps, WriterRejectsTableDetachedFromAllSheets) {
  Workbook wb = Workbook::create();
  TableMetadata table;
  table.id = 1;
  table.name = "Detached";
  table.display_name = "Detached";
  table.sheet_index = 1;
  table.ref = "A1:A2";
  wb.set_tables({table});
  auto written = io::write_ooxml(wb);
  ASSERT_FALSE(static_cast<bool>(written));
  EXPECT_EQ(written.error().code, FormulonErrorCode::kIoWriteFailed);
}

TEST(WorkbookSheetOps, RemoveFreezesReferencingFormulaBeforeSameNameIsReadded) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Source");
  wb.add_sheet("Dependent");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(42))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1, 0, 0, "=Source!A1")));
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(0)));
  ASSERT_EQ(wb.sheet(0).name(), "Dependent");
  ASSERT_NE(wb.sheet(0).cell_at(0, 0), nullptr);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=#REF!A1");

  wb.add_sheet("Source");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1, 0, 0, Value::number(99))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value value = wb.sheet(0).cell_at(0, 0)->cached_value;
  ASSERT_TRUE(value.is_error());
  EXPECT_EQ(value.as_error(), ErrorCode::Ref);
}

TEST(WorkbookSheetOps, AppendReportsTheIndexOfTheSheetItAppended) {
  Workbook wb = Workbook::create_empty();
  EXPECT_EQ(wb.add_sheet("First"), 0U);
  EXPECT_EQ(wb.add_sheet("Second"), 1U);
  EXPECT_EQ(wb.add_sheet("Third"), 2U);

  ASSERT_EQ(wb.sheet_count(), 3U);
  EXPECT_EQ(wb.sheet(0).name(), "First");
  EXPECT_EQ(wb.sheet(1).name(), "Second");
  EXPECT_EQ(wb.sheet(2).name(), "Third");
}

TEST(WorkbookSheetOps, AppendedSheetStaysReachableAcrossLaterAppends) {
  Workbook wb = Workbook::create_empty();
  const std::size_t first = wb.add_sheet("First");
  // Enough appends to force the underlying vector to reallocate at least
  // once past whatever capacity the first append reserved.
  for (int i = 0; i < 64; ++i) {
    wb.add_sheet("Filler" + std::to_string(i));
  }
  wb.sheet(first).set_cell_value(0U, 0U, Value::number(7.0));

  EXPECT_EQ(wb.sheet(first).name(), "First");
  const Cell* cell = wb.sheet(first).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->cached_value.as_number(), 7.0);
}

TEST(WorkbookSheetOps, AppendStopsAtTheSheetIdCeiling) {
  Workbook wb = Workbook::create_empty();
  std::string name;
  for (std::size_t i = 0; i < Workbook::kMaxSheets; ++i) {
    name.assign("S");
    name.append(std::to_string(i));
    ASSERT_EQ(wb.add_sheet(name), i) << "rejected at sheet " << i;
  }
  ASSERT_EQ(wb.sheet_count(), Workbook::kMaxSheets);

  auto validated = wb.add_sheet_validated("Overflow");
  ASSERT_FALSE(static_cast<bool>(validated));
  EXPECT_EQ(validated.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(validated.error().context, "part=sheets requested=65536 limit=65535");

  // The name-unchecked overload has no error channel, but it must not grow
  // the workbook past the ceiling either, and the index it reports back must
  // not name a sheet the caller could then mutate by mistake.
  EXPECT_EQ(wb.add_sheet("Overflow"), Workbook::kMaxSheets);
  EXPECT_EQ(wb.sheet_count(), Workbook::kMaxSheets);
  EXPECT_EQ(wb.sheet(Workbook::kMaxSheets - 1U).name(), "S" + std::to_string(Workbook::kMaxSheets - 1U));
}

TEST(WorkbookSheetOps, RemoveRejectsLastSheet) {
  Workbook wb = Workbook::create();  // single Sheet1
  auto r = wb.remove_sheet(0);
  ASSERT_FALSE(static_cast<bool>(r));
  EXPECT_EQ(r.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(wb.sheet_count(), 1U);
}

TEST(WorkbookSheetOps, RemoveRejectsOutOfRange) {
  Workbook wb = ThreeSheetWorkbook();
  auto r = wb.remove_sheet(kOutOfRangeIndex);
  ASSERT_FALSE(static_cast<bool>(r));
  EXPECT_EQ(r.error().code, FormulonErrorCode::kSheetIndexOutOfRange);
}

TEST(WorkbookSheetOps, RemoveFreezesWorkbookScopedNamesTargetingRemovedSheet) {
  Workbook wb = ThreeSheetWorkbook();
  std::vector<DefinedName> names;
  DefinedName keep;
  keep.name = "Keeper";
  keep.formula = "Alpha!$A$1";
  keep.local_sheet_id = -1;
  names.push_back(keep);

  DefinedName frozen;
  frozen.name = "Goner";
  frozen.formula = "Beta!$A$1";
  frozen.local_sheet_id = -1;
  names.push_back(frozen);
  wb.set_defined_names(std::move(names));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));

  ASSERT_EQ(wb.defined_names().size(), 2U);
  EXPECT_EQ(wb.defined_names()[0].name, "Keeper");
  EXPECT_EQ(wb.defined_names()[1].name, "Goner");
  EXPECT_EQ(wb.defined_names()[1].formula, "#REF!$A$1");
}

TEST(WorkbookSheetOps, RemoveAdjustsSheetScopedLocalIds) {
  Workbook wb = ThreeSheetWorkbook();
  std::vector<DefinedName> names;
  DefinedName scoped_alpha;
  scoped_alpha.name = "A";
  scoped_alpha.formula = "$A$1";
  scoped_alpha.local_sheet_id = 0;
  names.push_back(scoped_alpha);

  DefinedName scoped_gamma;
  scoped_gamma.name = "G";
  scoped_gamma.formula = "$A$1";
  scoped_gamma.local_sheet_id = 2;
  names.push_back(scoped_gamma);
  wb.set_defined_names(std::move(names));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));  // remove Beta

  ASSERT_EQ(wb.defined_names().size(), 2U);
  EXPECT_EQ(wb.defined_names()[0].local_sheet_id, 0);  // Alpha still at 0
  EXPECT_EQ(wb.defined_names()[1].local_sheet_id, 1);  // Gamma shifted down
}

// Sheet1..Sheet3 with A1:A5 holding the row number times ten on every sheet.
Workbook ThreeNumberedSheets() {
  Workbook wb = Workbook::create_empty();
  for (const char* name : {"Sheet1", "Sheet2", "Sheet3"}) {
    wb.add_sheet(name);
  }
  for (std::uint32_t sheet = 0; sheet < 3U; ++sheet) {
    for (std::uint32_t row = 0; row < 5U; ++row) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(sheet, row, 0, Value::number((row + 1.0) * 10.0))));
    }
  }
  return wb;
}

const DefinedName* FindName(const Workbook& wb, std::string_view name, std::int32_t local_sheet_id) {
  for (const DefinedName& entry : wb.defined_names()) {
    if (entry.name == name && entry.local_sheet_id == local_sheet_id) {
      return &entry;
    }
  }
  return nullptr;
}

// A removed sheet's local name that another sheet spells `Sheet2!LN`, with no
// workbook-scoped namesake, is promoted to workbook scope and read as `[0]!LN`.
TEST(WorkbookSheetOps, RemovePromotesAReferencedLocalNameToWorkbookScope) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.set_defined_names({DefinedName{"LN", "Sheet2!$A$1", 1, false, ""},
                        DefinedName{"Nm2", "Sheet2!$A$1", -1, false, ""},
                        DefinedName{"Nm3", "Sheet2!$A$1:$B$2", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, "=Sheet2!LN")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 3, "=Sheet2!LN+1")));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->formula_text, "=[0]!LN");
  EXPECT_EQ(wb.sheet(0).cell_at(2, 3)->formula_text, "=[0]!LN+1");
  const DefinedName* promoted = FindName(wb, "LN", -1);
  ASSERT_NE(promoted, nullptr);
  EXPECT_EQ(promoted->formula, "#REF!$A$1");
  EXPECT_EQ(wb.defined_names().size(), 3U);
}

// A referenced local name with a workbook-scoped namesake is dropped and its
// references bind to the workbook name; an unreferenced local name is dropped.
TEST(WorkbookSheetOps, RemoveRebindsToTheWorkbookNameAndDropsUnreferencedLocals) {
  Workbook wb = ThreeNumberedSheets();
  wb.set_defined_names(
      {DefinedName{"LN", "Sheet2!$A$1", 1, false, ""}, DefinedName{"Lonely", "Sheet2!$A$3", 1, false, ""},
       DefinedName{"Other", "Sheet3!$A$4", 1, false, ""}, DefinedName{"LN", "Sheet3!$A$2", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, "=Sheet2!LN")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 3, "=LN")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2, 3, "=Sheet2!Other")));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->formula_text, "=[0]!LN");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 3)->formula_text, "=LN");
  EXPECT_EQ(wb.sheet(0).cell_at(2, 3)->formula_text, "=[0]!Other");
  ASSERT_EQ(wb.defined_names().size(), 2U);
  const DefinedName* book_ln = FindName(wb, "LN", -1);
  ASSERT_NE(book_ln, nullptr);
  EXPECT_EQ(book_ln->formula, "Sheet3!$A$2");
  const DefinedName* other = FindName(wb, "Other", -1);
  ASSERT_NE(other, nullptr);
  EXPECT_EQ(other->formula, "Sheet3!$A$4");
  EXPECT_EQ(FindName(wb, "Lonely", -1), nullptr);
  EXPECT_EQ(FindName(wb, "Lonely", 1), nullptr);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const double expected[] = {20.0, 20.0, 40.0};
  for (std::uint32_t row = 0; row < 3U; ++row) {
    const Value value = wb.sheet(0).resolve_cell_value(row, 3);
    ASSERT_TRUE(value.is_number()) << row;
    EXPECT_DOUBLE_EQ(value.as_number(), expected[row]) << row;
  }
}

// A promoted name sits beside another sheet's local namesake: `[0]!LN` reads
// the promoted name, that sheet's bare `LN` still reads its own local.
TEST(WorkbookSheetOps, RemovePromotedNameLeavesAnotherSheetsLocalNamesakeAlone) {
  Workbook wb = ThreeNumberedSheets();
  wb.set_defined_names(
      {DefinedName{"LN", "Sheet3!$A$2", 1, false, ""}, DefinedName{"LN", "Sheet3!$A$3", 2, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, "=Sheet2!LN")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(2, 0, 3, "=LN")));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->formula_text, "=[0]!LN");
  EXPECT_EQ(wb.sheet(1).cell_at(0, 3)->formula_text, "=LN");
  ASSERT_NE(FindName(wb, "LN", -1), nullptr);
  ASSERT_NE(FindName(wb, "LN", 1), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value promoted = wb.sheet(0).resolve_cell_value(0, 3);
  ASSERT_TRUE(promoted.is_number());
  EXPECT_DOUBLE_EQ(promoted.as_number(), 20.0);
  const Value local = wb.sheet(1).resolve_cell_value(0, 3);
  ASSERT_TRUE(local.is_number());
  EXPECT_DOUBLE_EQ(local.as_number(), 30.0);
}

std::string SavedPart(const std::vector<std::uint8_t>& package, std::string_view part) {
  io::ZipReader zip;
  if (!zip.open(io::ByteSpan{package.data(), package.size()})) {
    return {};
  }
  auto entry = zip.read_entry(part);
  if (!entry) {
    return {};
  }
  return std::string(entry.value().begin(), entry.value().end());
}

// Promotion closes over the qualified `Sheet2!N` references in promoted bodies
// only: an unqualified `MB` and an unreferenced chain (JA -> JB) are dropped.
TEST(WorkbookSheetOps, RemovePromotionClosureCountsOnlyQualifiedReferences) {
  Workbook wb = Workbook::create_empty();
  for (const char* name : {"Sheet1", "Sheet2", "Sheet3"}) {
    wb.add_sheet(name);
  }
  for (std::uint32_t row = 0; row < 10U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(2, row, 0, Value::number((row + 1.0) * 10.0))));
  }
  wb.set_defined_names({DefinedName{"PA", "Sheet2!PB", 1, false, ""}, DefinedName{"PB", "Sheet2!PC", 1, false, ""},
                        DefinedName{"PC", "Sheet3!$A$4", 1, false, ""}, DefinedName{"KB", "Sheet2!KA+1", 1, false, ""},
                        DefinedName{"KA", "Sheet3!$A$3", 1, false, ""}, DefinedName{"QA", "Sheet2!QB+1", 1, false, ""},
                        DefinedName{"QB", "Sheet2!$A$1", 1, false, ""}, DefinedName{"JA", "Sheet2!JB", 1, false, ""},
                        DefinedName{"JB", "Sheet3!$A$5", 1, false, ""}, DefinedName{"MA", "MB+1", 1, false, ""},
                        DefinedName{"MB", "Sheet3!$A$6", 1, false, ""}});
  const char* const cells[] = {"=Sheet2!PA", "=Sheet2!KB", "=Sheet2!QA", "=Sheet2!MA"};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 3, cells[row])));
  }

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));

  const std::pair<const char*, const char*> kept[] = {{"KA", "Sheet3!$A$3"}, {"KB", "[0]!KA+1"}, {"MA", "MB+1"},
                                                      {"PA", "[0]!PB"},      {"PB", "[0]!PC"},   {"PC", "Sheet3!$A$4"},
                                                      {"QA", "[0]!QB+1"},    {"QB", "#REF!$A$1"}};
  EXPECT_EQ(wb.defined_names().size(), std::size(kept));
  for (const auto& [name, body] : kept) {
    const DefinedName* entry = FindName(wb, name, -1);
    ASSERT_NE(entry, nullptr) << name;
    EXPECT_EQ(entry->formula, body) << name;
  }
  for (const char* dropped : {"MB", "JA", "JB"}) {
    EXPECT_EQ(FindName(wb, dropped, -1), nullptr) << dropped;
  }

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value pa = wb.sheet(0).resolve_cell_value(0, 3);
  ASSERT_TRUE(pa.is_number());
  EXPECT_DOUBLE_EQ(pa.as_number(), 40.0);
  const Value kb = wb.sheet(0).resolve_cell_value(1, 3);
  ASSERT_TRUE(kb.is_number());
  EXPECT_DOUBLE_EQ(kb.as_number(), 31.0);
  EXPECT_TRUE(wb.sheet(0).resolve_cell_value(2, 3).is_error());
  EXPECT_TRUE(wb.sheet(0).resolve_cell_value(3, 3).is_error());

  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved));
  pugi::xml_document workbook_xml;
  ASSERT_TRUE(workbook_xml.load_string(SavedPart(saved.value(), "xl/workbook.xml").c_str()));
  const pugi::xml_node qb =
      workbook_xml.child("workbook").child("definedNames").find_child_by_attribute("definedName", "name", "QB");
  ASSERT_TRUE(qb);
  EXPECT_STREQ(qb.child_value(), "#REF!");
}

// A lambda call's `Sheet2!Fn` callee keeps Fn: the call survives as `[0]!Fn(3)`
// with its dynamic-array mark from entry.
TEST(WorkbookSheetOps, RemovePromotesALambdaCalleeAndKeepsTheCall) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.set_defined_names(
      {DefinedName{"Fn", "LAMBDA(x,x*2)", 1, false, ""}, DefinedName{"Gn", "LAMBDA(x,x*3)", 1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, "=Sheet2!Fn(3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1, 3, "=ISREF(Sheet2!Gn)")));

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));

  EXPECT_EQ(wb.sheet(0).cell_at(0, 3)->formula_text, "=[0]!Fn(3)");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 3)->formula_text, "=ISREF([0]!Gn)");
  ASSERT_NE(FindName(wb, "Fn", -1), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value value = wb.sheet(0).resolve_cell_value(0, 3);
  ASSERT_TRUE(value.is_number());
  EXPECT_DOUBLE_EQ(value.as_number(), 6.0);

  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved));
  pugi::xml_document sheet_xml;
  ASSERT_TRUE(sheet_xml.load_string(SavedPart(saved.value(), "xl/worksheets/sheet1.xml").c_str()));
  const pugi::xml_node d1 = sheet_xml.child("worksheet").child("sheetData").find_node([](const pugi::xml_node& node) {
    return std::string_view(node.name()) == "c" && std::string_view(node.attribute("r").value()) == "D1";
  });
  ASSERT_TRUE(d1);
  EXPECT_TRUE(d1.attribute("cm"));
  EXPECT_STREQ(d1.child("f").attribute("t").value(), "array");
  EXPECT_STREQ(d1.child("f").child_value(), "[0]!Fn(3)");

  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message;
  auto xlsb_read = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().data(), xlsb.value().size()});
  ASSERT_TRUE(static_cast<bool>(xlsb_read)) << xlsb_read.error().message;
  Workbook& reloaded = xlsb_read.value().workbook;
  ASSERT_NE(reloaded.sheet(0).cell_at(0, 3), nullptr);
  EXPECT_EQ(reloaded.sheet(0).cell_at(0, 3)->formula_text, "=[0]!Fn(3)");
  ASSERT_TRUE(static_cast<bool>(reloaded.recalc(eval::default_registry())));
  const Value reloaded_value = reloaded.sheet(0).resolve_cell_value(0, 3);
  ASSERT_TRUE(reloaded_value.is_number());
  EXPECT_DOUBLE_EQ(reloaded_value.as_number(), 6.0);
}

TEST(WorkbookSheetOps, MoveForwardRearrangesSheets) {
  Workbook wb = ThreeSheetWorkbook();
  // Move Alpha (0) to position 2 (the end). Excel UI semantics:
  // `to_index == 2`, not `3`.
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0, 2)));
  EXPECT_EQ(wb.sheet(0).name(), "Beta");
  EXPECT_EQ(wb.sheet(1).name(), "Gamma");
  EXPECT_EQ(wb.sheet(2).name(), "Alpha");
}

TEST(WorkbookSheetOps, MoveBackwardRearrangesSheets) {
  Workbook wb = ThreeSheetWorkbook();
  // Move Gamma (2) to position 0.
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(2, 0)));
  EXPECT_EQ(wb.sheet(0).name(), "Gamma");
  EXPECT_EQ(wb.sheet(1).name(), "Alpha");
  EXPECT_EQ(wb.sheet(2).name(), "Beta");
}

TEST(WorkbookSheetOps, MoveNoOpAcceptsSamePosition) {
  Workbook wb = ThreeSheetWorkbook();
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(1, 1)));
  EXPECT_EQ(wb.sheet(0).name(), "Alpha");
  EXPECT_EQ(wb.sheet(1).name(), "Beta");
  EXPECT_EQ(wb.sheet(2).name(), "Gamma");
}

TEST(WorkbookSheetOps, MoveRejectsOutOfRange) {
  Workbook wb = ThreeSheetWorkbook();
  auto r1 = wb.move_sheet(kOutOfRangeIndex, 0);
  ASSERT_FALSE(static_cast<bool>(r1));
  EXPECT_EQ(r1.error().code, FormulonErrorCode::kSheetIndexOutOfRange);

  auto r2 = wb.move_sheet(0, kOutOfRangeIndex);
  ASSERT_FALSE(static_cast<bool>(r2));
  EXPECT_EQ(r2.error().code, FormulonErrorCode::kSheetIndexOutOfRange);
}

TEST(WorkbookSheetOps, MoveAdjustsSheetScopedLocalIds) {
  Workbook wb = ThreeSheetWorkbook();
  std::vector<DefinedName> names;
  DefinedName name_alpha;
  name_alpha.name = "A";
  name_alpha.formula = "$A$1";
  name_alpha.local_sheet_id = 0;
  DefinedName name_beta;
  name_beta.name = "B";
  name_beta.formula = "$A$1";
  name_beta.local_sheet_id = 1;
  DefinedName name_gamma;
  name_gamma.name = "C";
  name_gamma.formula = "$A$1";
  name_gamma.local_sheet_id = 2;
  names.push_back(name_alpha);
  names.push_back(name_beta);
  names.push_back(name_gamma);
  wb.set_defined_names(std::move(names));

  // Move sheet 0 (Alpha) to position 2: post-removal layout is
  // [Beta, Gamma, Alpha]. Alpha was scope 0 -> now 2; Beta was 1 -> 0;
  // Gamma was 2 -> 1.
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0, 2)));
  EXPECT_EQ(wb.defined_names()[0].local_sheet_id, 2);  // A (Alpha)
  EXPECT_EQ(wb.defined_names()[1].local_sheet_id, 0);  // B (Beta)
  EXPECT_EQ(wb.defined_names()[2].local_sheet_id, 1);  // C (Gamma)
}

TEST(WorkbookSheetOps, RemoveMiddleSheetRepointsCrossSheetDependencies) {
  Workbook wb = ThreeSheetWorkbook();                                                // Alpha(0), Beta(1), Gamma(2)
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(2, 0, 0, Value::number(100.0))));  // Gamma!A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=Gamma!A1")));         // Alpha!A1
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 100.0);

  // Remove Beta (index 1); Gamma slides to index 1.
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(1)));
  EXPECT_EQ(wb.sheet(1).name(), "Gamma");
  // Recalc after the structural change re-reads Gamma at its new index.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 100.0);

  // Edit Gamma (now index 1); the dependent Alpha!A1 must re-evaluate.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1, 0, 0, Value::number(300.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 300.0)
      << "cross-sheet dependent stale after removing a preceding sheet";
}

// Excel's formula bar after deleting the sheet a reference names: `#REF!`
// followed by the address as it was written. The value is `#REF!`.
TEST(WorkbookSheetOps, RemoveSheetKeepsTheAddressAfterRef) {
  const struct {
    const char* entered;
    const char* after;
  } kCases[] = {
      {"=Gamma!A1", "=#REF!A1"},
      {"=Gamma!$A$1", "=#REF!$A$1"},
      {"=SUM(Gamma!A1:A5)", "=SUM(#REF!A1:A5)"},
      {"=SUM(Gamma!A:A)", "=SUM(#REF!A:A)"},
      {"=SUM(Gamma!A:B)", "=SUM(#REF!A:B)"},
      {"=SUM(Gamma!1:3)", "=SUM(#REF!1:3)"},
      {"=SUM(Gamma:Gamma!A1)", "=SUM(#REF!A1)"},
      {"=SUM(Gamma:Gamma!A1:B2)", "=SUM(#REF!A1:B2)"},
  };
  Workbook wb = ThreeSheetWorkbook();  // Alpha(0), Beta(1), Gamma(2)
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(2, 0, 0, Value::number(5.0))));
  std::uint32_t row = 0;
  for (const auto& c : kCases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row++, 0, c.entered))) << c.entered;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  row = 0;
  for (const auto& c : kCases) {
    const Cell* cell = wb.sheet(0).cell_at(row++, 0);
    ASSERT_NE(cell, nullptr) << c.entered;
    EXPECT_EQ(cell->formula_text, c.after) << c.entered;
    ASSERT_TRUE(cell->cached_value.is_error()) << c.entered;
    EXPECT_EQ(cell->cached_value.as_error(), ErrorCode::Ref) << c.entered;
  }
}

// A span that loses one endpoint sheet and is left on one sheet is spelled as
// that sheet's own reference, and still reads it.
TEST(WorkbookSheetOps, RemoveSpanEndpointLeavesASingleSheetReference) {
  Workbook wb = ThreeSheetWorkbook();  // Alpha(0), Beta(1), Gamma(2)
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1, 1, 1, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(2, 0, 0, Value::number(40.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=SUM(Beta:Gamma!A1:B2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 43.0);

  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2)));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=SUM(Beta!A1:B2)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 3.0);
}

// `Gamma!#REF!` keeps naming its sheet: a rename carries it along, and
// deleting that sheet leaves Excel's `#REF!#REF!`.
TEST(WorkbookSheetOps, QualifiedRefErrorFollowsRenameAndDeletesToDoubleRef) {
  Workbook wb = ThreeSheetWorkbook();  // Alpha(0), Beta(1), Gamma(2)
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=Gamma!#REF!*2")));
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(2, "Ren")));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=Ren!#REF!*2");
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2)));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, "=#REF!#REF!*2");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value value = wb.sheet(0).cell_at(0, 0)->cached_value;
  ASSERT_TRUE(value.is_error());
  EXPECT_EQ(value.as_error(), ErrorCode::Ref);
}

TEST(WorkbookSheetOps, MoveSheetRepointsCrossSheetDependencies) {
  Workbook wb = ThreeSheetWorkbook();                                               // Alpha(0), Beta(1), Gamma(2)
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(2, 0, 0, Value::number(10.0))));  // Gamma!A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 0, "=Gamma!A1")));        // Alpha!A1
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value.as_number(), 10.0);

  // Move Alpha (0) to the end: layout becomes [Beta, Gamma, Alpha].
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0, 2)));
  EXPECT_EQ(wb.sheet(1).name(), "Gamma");
  EXPECT_EQ(wb.sheet(2).name(), "Alpha");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(2).cell_at(0, 0)->cached_value.as_number(), 10.0);

  // Edit Gamma (now index 1); Alpha (now index 2) must re-evaluate.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1, 0, 0, Value::number(42.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(2).cell_at(0, 0)->cached_value.as_number(), 42.0)
      << "cross-sheet dependent stale after moving a sheet";
}

TEST(WorkbookSheetOps, SetDefinedNameAddsEntry) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Pi", "=3.14159")));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  EXPECT_EQ(wb.defined_names()[0].name, "Pi");
  EXPECT_EQ(wb.defined_names()[0].formula, "3.14159");
  EXPECT_EQ(wb.defined_names()[0].local_sheet_id, -1);
}

TEST(WorkbookSheetOps, SetDefinedNameUpdatesExisting) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Pi", "=3.14")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("PI", "=3.14159")));
  ASSERT_EQ(wb.defined_names().size(), 1U);
  // The update takes the new spelling, as Excel's Names.Add does.
  EXPECT_EQ(wb.defined_names()[0].name, "PI");
  EXPECT_EQ(wb.defined_names()[0].formula, "3.14159");
}

TEST(WorkbookSheetOps, DefinedNameAcceptsFormulaWithOrWithoutLeadingEquals) {
  Workbook wb = Workbook::create();
  for (const char* formula : {"=1+1", "1+1"}) {
    SCOPED_TRACE(formula);
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("GlobalTotal", formula)));
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("LocalTotal", formula, 0)));
    ASSERT_EQ(wb.defined_names().size(), 2U);
    EXPECT_EQ(wb.defined_names()[0].formula, "1+1");
    EXPECT_EQ(wb.defined_names()[1].formula, "1+1");
  }
}

TEST(WorkbookSheetOps, DefinedNameRejectsMissingBodyAndSecondLeadingEquals) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Total", "1")));
  for (const char* formula : {"=", "==1"}) {
    SCOPED_TRACE(formula);
    const auto key = wb.resolve_defined_name_key("Total", formula, -1);
    ASSERT_FALSE(static_cast<bool>(key));
    EXPECT_EQ(key.error().code, FormulonErrorCode::kParserUnexpectedToken);
    const auto result = wb.set_defined_name("Total", formula);
    ASSERT_FALSE(static_cast<bool>(result));
    EXPECT_EQ(result.error().code, FormulonErrorCode::kParserUnexpectedToken);
    EXPECT_EQ(result.error().context, "field=formula");
    ASSERT_EQ(wb.defined_names().size(), 1U);
    EXPECT_EQ(wb.defined_names()[0].formula, "1");
  }
}

TEST(WorkbookSheetOps, SavedDefinedNamesHaveNoLeadingEquals) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("GlobalTotal", "=1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("LocalRange", "=Sheet1!$A$1", 0)));

  auto saved = wb.save();
  ASSERT_TRUE(static_cast<bool>(saved));
  pugi::xml_document workbook_xml;
  ASSERT_TRUE(workbook_xml.load_string(SavedPart(saved.value(), "xl/workbook.xml").c_str()));
  const pugi::xml_node names = workbook_xml.child("workbook").child("definedNames");
  const pugi::xml_node total = names.find_child_by_attribute("definedName", "name", "GlobalTotal");
  const pugi::xml_node range = names.find_child_by_attribute("definedName", "name", "LocalRange");
  ASSERT_TRUE(total);
  ASSERT_TRUE(range);
  EXPECT_STREQ(total.child_value(), "1+1");
  EXPECT_STREQ(range.child_value(), "Sheet1!$A$1");
}

TEST(WorkbookSheetOps, SetDefinedNameEmptyFormulaRemovesEntry) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Pi", "=3.14")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Pi", "")));
  EXPECT_TRUE(wb.defined_names().empty());
}

TEST(WorkbookSheetOps, SetDefinedNameEmptyFormulaOnMissingNameIsNoOp) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Missing", "")));
  EXPECT_TRUE(wb.defined_names().empty());
}

TEST(WorkbookSheetOps, SetDefinedNameRejectsEmptyName) {
  Workbook wb = Workbook::create();
  auto r = wb.set_defined_name("", "=1");
  ASSERT_FALSE(static_cast<bool>(r));
  EXPECT_EQ(r.error().code, FormulonErrorCode::kInvalidArgument);
}

TEST(WorkbookSheetOps, BulkDefinedNameReplacementReindexesAliasesAndPreservesUnrelatedSpill) {
  // Origin, not BASE: a removed name that is also a built-in evaluates as a
  // function value instead of #NAME?.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(2.0))));

  wb.set_defined_names({DefinedName{"Origin", "=A1", -1, false, ""}, DefinedName{"Alias", "=Origin", -1, false, ""},
                        DefinedName{"UnrelatedSpill", "=SEQUENCE(2,1)", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=Alias")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=UnrelatedSpill")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U).as_number(), 1.0);
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(1U, 3U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(1U, 3U).as_number(), 2.0);

  // Retarget Origin while keeping Alias unchanged. The unrelated named spill
  // changes only its comment/hidden metadata and must stay committed while
  // the affected alias formula is re-registered.
  wb.set_defined_names({DefinedName{"Origin", "=A2", -1, false, ""}, DefinedName{"Alias", "=Origin", -1, false, ""},
                        DefinedName{"UnrelatedSpill", "=SEQUENCE(2,1)", -1, true, "preserve"}});
  const Value spill_before_recalc = wb.sheet(0U).resolve_cell_value(1U, 3U);
  ASSERT_TRUE(spill_before_recalc.is_number());
  EXPECT_DOUBLE_EQ(spill_before_recalc.as_number(), 2.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U).as_number(), 2.0);
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(1U, 3U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(1U, 3U).as_number(), 2.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(8.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U).as_number(), 8.0);

  // Removing Origin also removes the value behind Alias. The unrelated spill
  // remains available and is not swept by the name-list replacement.
  wb.set_defined_names({DefinedName{"Alias", "=Origin", -1, false, ""},
                        DefinedName{"UnrelatedSpill", "=SEQUENCE(2,1)", -1, true, "preserve"}});
  const Value spill_before_remove_recalc = wb.sheet(0U).resolve_cell_value(1U, 3U);
  ASSERT_TRUE(spill_before_remove_recalc.is_number());
  EXPECT_DOUBLE_EQ(spill_before_remove_recalc.as_number(), 2.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value removed_alias = wb.sheet(0U).resolve_cell_value(0U, 1U);
  ASSERT_TRUE(removed_alias.is_error());
  EXPECT_EQ(removed_alias.as_error(), ErrorCode::Name);
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(1U, 3U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(1U, 3U).as_number(), 2.0);
}

TEST(WorkbookSheetOps, BulkDefinedNamesRespectGlobalAndLocalScopes) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Alpha");
  wb.add_sheet("Beta");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 1U, 0U, Value::number(20.0))));
  wb.set_defined_names(
      {DefinedName{"Rate", "=Alpha!A1", -1, false, ""}, DefinedName{"Rate", "=Beta!A1", 1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=Rate")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 0U, 1U, "=Rate")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(0U, 1U).is_number());
  ASSERT_TRUE(wb.sheet(1U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U).as_number(), 1.0);
  EXPECT_DOUBLE_EQ(wb.sheet(1U).resolve_cell_value(0U, 1U).as_number(), 2.0);

  wb.set_defined_names(
      {DefinedName{"Rate", "=Alpha!A1", -1, false, ""}, DefinedName{"Rate", "=Beta!A2", 1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(0U, 1U).is_number());
  ASSERT_TRUE(wb.sheet(1U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U).as_number(), 1.0);
  EXPECT_DOUBLE_EQ(wb.sheet(1U).resolve_cell_value(0U, 1U).as_number(), 20.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 1U, 0U, Value::number(30.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(1U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(1U).resolve_cell_value(0U, 1U).as_number(), 30.0);
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(0U, 1U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(0U, 1U).as_number(), 1.0);
}

TEST(WorkbookSheetOps, BulkDefinedNameAdditionRecoversCachedNameError) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=Later")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value before = wb.sheet(0U).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(before.is_error());
  EXPECT_EQ(before.as_error(), ErrorCode::Name);
  wb.set_defined_names({DefinedName{"Later", "=42", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value after = wb.sheet(0U).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(after.is_number());
  EXPECT_DOUBLE_EQ(after.as_number(), 42.0);
}

TEST(WorkbookSheetOps, BulkDefinedNameMetadataChangePreservesCommittedSpill) {
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"Array", "=SEQUENCE(2,1)", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=Array")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  wb.set_defined_names({DefinedName{"ARRAY", "=SEQUENCE(2,1)", -1, true, "comment"}});
  const Value tail = wb.sheet(0U).resolve_cell_value(1U, 0U);
  ASSERT_TRUE(tail.is_number());
  EXPECT_DOUBLE_EQ(tail.as_number(), 2.0);
  auto recalc = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc));
  EXPECT_EQ(recalc.value().cells_evaluated, 0U);
}

TEST(WorkbookSheetOps, LoadedDefinedNameAliasesStayLiveAfterSourceEdit) {
  Workbook src = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(src.set_cell_value(0U, 0U, 0U, Value::number(5.0))));
  src.set_defined_names({DefinedName{"Base", "=A1", -1, false, ""}, DefinedName{"Alias", "=Base", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(src.set_cell_formula(0U, 0U, 1U, "=Alias")));
  ASSERT_TRUE(static_cast<bool>(src.recalc(eval::default_registry())));
  auto saved = src.save();
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;

  auto loaded = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook& dst = loaded.value().workbook;
  ASSERT_TRUE(static_cast<bool>(dst.recalc(eval::default_registry())));
  const Value first = dst.sheet(0U).resolve_cell_value(0U, 1U);
  ASSERT_TRUE(first.is_number());
  EXPECT_DOUBLE_EQ(first.as_number(), 5.0);

  ASSERT_TRUE(static_cast<bool>(dst.set_cell_value(0U, 0U, 0U, Value::number(9.0))));
  ASSERT_TRUE(static_cast<bool>(dst.recalc(eval::default_registry())));
  const Value after_edit = dst.sheet(0U).resolve_cell_value(0U, 1U);
  ASSERT_TRUE(after_edit.is_number());
  EXPECT_DOUBLE_EQ(after_edit.as_number(), 9.0);
}

}  // namespace
}  // namespace formulon
