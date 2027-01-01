//
// Reachability tests for the save/load loss counters that reach callers
// through `fm_read_diagnostics_info_t` / `fm_save_diagnostics_info_t`.
//
// The events these count are also emitted as structured-log records, but
// the shipping default for that log is off, so the counters are the only
// caller-visible signal. Each test therefore drives the workbook into the
// state that produces the event and asserts the counter, rather than
// asserting the counter's presence.

#include "io/package_diagnostics.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "default_content_type.h"
#include "eval/iterative_solver.h"
#include "gtest/gtest.h"
#include "io/cf_reader.h"
#include "io/ooxml/emission_plan.h"
#include "io/ooxml/relationship_writer.h"
#include "io/ooxml/workbook_xml_builder.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/sheet_overlay_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/retained_part_fingerprint.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pugixml.hpp"
#include "support/ooxml_package_fixture.h"
#include "table.h"
#include "unknown_relationship.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

Workbook OneSheetWorkbook() {
  Workbook wb = Workbook::create();
  wb.set_cell_value(0, 0, 0, Value::number(1.0));
  return wb;
}

/// A one-sheet workbook whose passthrough copy of `styles_path` loses to the generated styles part, so the save
/// counts it as dropped; a relationship to it is lost with it.
Workbook WorkbookLosingStyles(const char* styles_path) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart stale;
  stale.path = styles_path;
  stale.bytes = {'<', '/', '>'};
  wb.set_passthrough_parts({std::move(stale)});
  return wb;
}

/// A one-sheet workbook whose unmodelled copy of the workbook part loses to the generated one in an .xlsb save.
Workbook WorkbookLosingTheXlsbWorkbookPart() {
  Workbook wb = OneSheetWorkbook();
  wb.set_passthrough_parts({PassthroughPart(
      "xl/workbook.bin", "application/vnd.ms-excel.sheet.binary.macroEnabled.main", std::vector<std::uint8_t>{0U})});
  return wb;
}

UnknownRelationship OrphanTo(const char* target) {
  UnknownRelationship rel;
  rel.id = "rId9";
  rel.type = "http://schemas.example.com/orphan";
  rel.target = target;
  return rel;
}

pugi::xml_document ParseWorksheet(const std::string& xml) {
  pugi::xml_document doc;
  const pugi::xml_parse_result parsed = doc.load_string(xml.c_str());
  EXPECT_TRUE(parsed) << parsed.description();
  return doc;
}

TEST(PassthroughPathIndex, KeepsFirstDuplicateAndFallsBackForUnpreparedOrResizedLists) {
  PassthroughPart zulu;
  zulu.path = "xl/zulu.xml";
  zulu.bytes = {0x01};
  PassthroughPart first_alpha;
  first_alpha.path = "xl/alpha.xml";
  first_alpha.bytes = {0x11};
  PassthroughPart second_alpha = first_alpha;
  second_alpha.bytes = {0x22};
  PassthroughPart late;
  late.path = "xl/late.xml";
  late.bytes = {0x33};
  std::vector<const PassthroughPart*> parts = {&zulu, &first_alpha, nullptr, &second_alpha};

  PassthroughPathIndex index;
  // A hand-built, not-yet-indexed list retains the old linear behavior.
  EXPECT_EQ(index.find(parts, "xl/alpha.xml"), &first_alpha);
  EXPECT_TRUE(index.contains(parts, "xl/zulu.xml"));
  EXPECT_FALSE(index.contains(parts, "xl/missing.xml"));

  index.reset(parts);
  // Sorting by path must not change which duplicate is returned.
  EXPECT_EQ(index.find(parts, "xl/alpha.xml"), &first_alpha);
  EXPECT_EQ(index.find(parts, "xl/zulu.xml"), &zulu);
  EXPECT_EQ(index.find(parts, "xl/null.xml"), nullptr);

  const std::vector<const PassthroughPart*> other = {&first_alpha, &zulu, &second_alpha, nullptr};
  EXPECT_EQ(index.find(other, "xl/zulu.xml"), &zulu);
  EXPECT_EQ(index.find(other, "xl/alpha.xml"), &first_alpha);

  // Appending after preparation invalidates the size check and uses the
  // null-safe linear fallback, so callers may still use arbitrary vectors.
  parts.push_back(&late);
  EXPECT_EQ(index.find(parts, "xl/late.xml"), &late);

  std::vector<const PassthroughPart*> sorted = {&first_alpha, &second_alpha, &zulu, nullptr};
  index.reset(sorted);
  EXPECT_EQ(index.find(sorted, "xl/alpha.xml"), &first_alpha);
  EXPECT_EQ(index.find(sorted, "xl/zulu.xml"), &zulu);
  EXPECT_EQ(index.find(sorted, "xl/missing.xml"), nullptr);
  auto moved = std::move(sorted);
  EXPECT_EQ(index.find(moved, "xl/zulu.xml"), &zulu);
}

// ---------------------------------------------------------------------------
// Save counters
// ---------------------------------------------------------------------------

TEST(OoxmlWriteDiagnostics, CleanWorkbookReportsNothingLost) {
  const Workbook wb = OneSheetWorkbook();
  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const WriteDiagnostics& d = result.value().diagnostics;
  EXPECT_EQ(d.downgraded_formula_count, 0U);
  EXPECT_EQ(d.deferred_feature_count, 0U);
  EXPECT_EQ(d.dropped_part_count, 0U);
  EXPECT_EQ(d.dropped_relationship_count, 0U);
  EXPECT_EQ(d.renumbered_part_count, 0U);
}

TEST(OoxmlWriteDiagnostics, PassthroughPartCollidingWithAGeneratedPathIsCounted) {
  Workbook wb = OneSheetWorkbook();
  // `xl/styles.xml` is always generated, so a preserved copy loses the
  // collision and is dropped from the package.
  PassthroughPart stale;
  stale.path = "xl/styles.xml";
  stale.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
  stale.bytes = {'<', '/', '>'};
  wb.set_passthrough_parts({std::move(stale)});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
  EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 0U);
}

// OPC compares part names case-insensitively, so a preserved copy whose name differs from a generated one only in
// case collides with it.
TEST(OoxmlWriteDiagnostics, PassthroughPartCollidingWithAGeneratedPathInAnotherCaseIsCounted) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart stale;
  stale.path = "xl/Styles.xml";
  stale.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
  stale.bytes = {'<', '/', '>'};
  wb.set_passthrough_parts({std::move(stale)});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{result.value().bytes.data(), result.value().bytes.size()})));
  EXPECT_FALSE(zip.has_entry("xl/Styles.xml"));
  EXPECT_TRUE(zip.has_entry("xl/styles.xml"));
}

TEST(OoxmlWriteDiagnostics, TwoPassthroughEntriesClaimingOnePathCountOneDrop) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart first;
  first.path = "xl/media/a.png";
  first.content_type = "image/png";
  first.bytes = {0x01};
  PassthroughPart duplicate = first;
  duplicate.bytes = {0x02};
  wb.set_passthrough_parts({std::move(first), std::move(duplicate)});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{result.value().bytes.data(), result.value().bytes.size()})));
  EXPECT_TRUE(zip.has_entry("xl/media/a.png"));
}

TEST(OoxmlWriteDiagnostics, TwoPassthroughPartsDifferingOnlyInCaseCountOneDrop) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart upper;
  upper.path = "xl/media/A.png";
  upper.content_type = "image/png";
  upper.bytes = {0x01};
  PassthroughPart lower = upper;
  lower.path = "xl/media/a.png";
  wb.set_passthrough_parts({std::move(upper), std::move(lower)});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{result.value().bytes.data(), result.value().bytes.size()})));
  EXPECT_NE(zip.has_entry("xl/media/A.png"), zip.has_entry("xl/media/a.png"));
}

TEST(OoxmlWriteDiagnostics, ASinglePackageScopeRelationshipDropCountsExactlyOne) {
  // `dropped_relationship_count` is fed from several sites; each has to
  // count one per dropped relationship, not one per pass. Drive exactly one
  // drop and assert equality rather than a threshold.
  Workbook wb = WorkbookLosingStyles("xl/styles.xml");
  wb.set_unknown_package_rels({OrphanTo("xl/styles.xml")});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 1U);
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
}

TEST(OoxmlWriteDiagnostics, ASingleWorkbookScopeRelationshipDropCountsExactlyOne) {
  Workbook wb = WorkbookLosingStyles("xl/styles.xml");
  wb.set_unknown_workbook_rels({OrphanTo("xl/styles.xml")});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 1U);
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
}

TEST(OoxmlWriteDiagnostics, TwoScopesDroppingOneRelationshipEachSumToTwo) {
  Workbook wb = WorkbookLosingStyles("xl/styles.xml");
  wb.set_unknown_package_rels({OrphanTo("xl/styles.xml")});
  wb.set_unknown_workbook_rels({OrphanTo("xl/styles.xml")});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 2U);
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
}

// A relationship takes its target's classification: one to a part the package never had loses nothing.
TEST(OoxmlWriteDiagnostics, ARelationshipToAPartThePackageNeverHadIsNotCounted) {
  Workbook wb = OneSheetWorkbook();
  wb.set_unknown_package_rels({OrphanTo("docProps/missing.xml")});
  wb.set_unknown_workbook_rels({OrphanTo("xl/missing.xml")});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 0U);
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 0U);
}

TEST(OoxmlWriteDiagnostics, OneLostPartRaisesBothTheDroppedPartAndRelationshipCounters) {
  // Pins the documented co-firing: the passthrough copy loses the path
  // collision, and the relationship that pointed at it can no longer be
  // emitted. That is ONE lost part observed twice, so the two counters read
  // 1 and 1 -- not 2 and 0, and not 1 and 0. A later change that
  // "de-duplicates" the apparent double count has to break this test.
  Workbook wb = OneSheetWorkbook();
  PassthroughPart stale;
  stale.path = "xl/styles.xml";
  stale.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
  stale.bytes = {'<', '/', '>'};
  wb.set_passthrough_parts({std::move(stale)});

  UnknownRelationship rel_to_dropped_part;
  rel_to_dropped_part.id = "rId9";
  rel_to_dropped_part.type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
  rel_to_dropped_part.target = "xl/styles.xml";
  wb.set_unknown_workbook_rels({std::move(rel_to_dropped_part)});

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const WriteDiagnostics& d = result.value().diagnostics;
  EXPECT_EQ(d.dropped_part_count, 1U);
  EXPECT_EQ(d.dropped_relationship_count, 1U);
  // Nothing else moved: one part, one relationship, no feature loss.
  EXPECT_EQ(d.downgraded_formula_count, 0U);
  EXPECT_EQ(d.deferred_feature_count, 0U);
  EXPECT_EQ(d.renumbered_part_count, 0U);
}

TEST(OoxmlWriteDiagnostics, TableWithoutAnIdIsCountedAsRenumbered) {
  Workbook wb = OneSheetWorkbook();
  TableMetadata table;
  table.id = 0;  // no usable id: the writer mints one
  table.name = "Table1";
  table.display_name = "Table1";
  table.ref = "A1:B2";
  table.sheet_index = 0;
  wb.mutable_tables().push_back(std::move(table));

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.renumbered_part_count, 1U);
  // The table part itself still ships; only its id changed.
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 0U);
}

// Two tables read with the same id would name one part. The first keeps the id and the second takes a fresh one,
// counted as renumbered, so the book still saves with both tables.
TEST(OoxmlWriteDiagnostics, ASecondTableRepeatingAnIdIsRenumbered) {
  Workbook wb = OneSheetWorkbook();
  for (const char* name : {"First", "Second"}) {
    TableMetadata table;
    table.id = 3;
    table.name = name;
    table.display_name = name;
    table.ref = std::string(name) == "First" ? "A1:B2" : "D1:E2";
    table.sheet_index = 0;
    wb.mutable_tables().push_back(std::move(table));
  }

  auto result = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.renumbered_part_count, 1U);
  const std::vector<std::uint8_t>& bytes = result.value().bytes;
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{bytes.data(), bytes.size()})));
  auto first = zip.read_entry("xl/tables/table3.xml");
  ASSERT_TRUE(static_cast<bool>(first));
  EXPECT_NE(std::string(first.value().begin(), first.value().end()).find("name=\"First\""), std::string::npos);
  auto back = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_EQ(back.value().workbook.tables().size(), 2U);
}

TEST(OoxmlWriteDiagnostics, TableNamingARemovedSheetFailsTheSaveRatherThanCountingALoss) {
  // The writer refuses this workbook outright, which is why
  // `deferred_feature_count` has no OOXML source: the caller loses the save,
  // not the table.
  Workbook wb = OneSheetWorkbook();
  TableMetadata table;
  table.id = 1;
  table.name = "Table1";
  table.ref = "A1:B2";
  table.sheet_index = 7;
  wb.mutable_tables().push_back(std::move(table));

  auto result = write_ooxml_with_result(wb);
  ASSERT_FALSE(static_cast<bool>(result));
  EXPECT_EQ(result.error().code, FormulonErrorCode::kIoWriteFailed);
}

TEST(OoxmlWriteDiagnostics, ANullSinkDiscardsTheCountsAndChangesNothingElse) {
  // Both halves of this feature accept a NULL sink. The write side is
  // header-exposed, so a caller that declines to collect must degrade
  // rather than crash -- and must still produce identical bytes.
  Workbook wb = OneSheetWorkbook();
  PassthroughPart stale;
  stale.path = "xl/styles.xml";
  stale.bytes = {'<', '/', '>'};
  UnknownRelationship orphan;
  orphan.id = "rId9";
  orphan.type = "http://schemas.example.com/orphan";
  orphan.target = "xl/styles.xml";
  TableMetadata table;
  table.id = 0;
  table.name = "Table1";
  table.ref = "A1:B2";
  table.sheet_index = 0;
  wb.set_passthrough_parts({std::move(stale)});
  wb.set_unknown_workbook_rels({std::move(orphan)});
  wb.mutable_tables().push_back(std::move(table));

  auto collected = write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(collected)) << collected.error().message();
  ASSERT_GT(collected.value().diagnostics.dropped_part_count, 0U);

  WriteDiagnostics unused;
  const EmissionPlan plan = BuildEmissionPlan(wb, /*generated_shared_strings=*/false, nullptr);
  const std::string package_rels = BuildPackageRels(wb, plan, nullptr);
  const std::string workbook_rels = BuildWorkbookRels(wb.sheet_count(), plan, wb, nullptr);
  EXPECT_FALSE(package_rels.empty());
  EXPECT_FALSE(workbook_rels.empty());
  EXPECT_EQ(unused.dropped_part_count, 0U);

  // The same plan built with a sink must agree on what it emitted.
  WriteDiagnostics collected_again;
  const EmissionPlan planned = BuildEmissionPlan(wb, /*generated_shared_strings=*/false, &collected_again);
  EXPECT_EQ(BuildPackageRels(wb, planned, &collected_again), package_rels);
  EXPECT_EQ(BuildWorkbookRels(wb.sheet_count(), planned, wb, &collected_again), workbook_rels);
  SettleDroppedRelationships(collected_again);
  EXPECT_EQ(collected_again.dropped_part_count, 1U);
  EXPECT_EQ(collected_again.dropped_relationship_count, 1U);
  EXPECT_EQ(collected_again.renumbered_part_count, 1U);
}

// ---------------------------------------------------------------------------
// Save counters: the XLSB half of the fields both writers produce
// ---------------------------------------------------------------------------

TEST(XlsbWriteDiagnostics, CleanWorkbookReportsNothingLost) {
  const Workbook wb = OneSheetWorkbook();
  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const WriteDiagnostics& d = result.value().diagnostics;
  EXPECT_EQ(d.downgraded_formula_count, 0U);
  EXPECT_EQ(d.deferred_feature_count, 0U);
  EXPECT_EQ(d.dropped_part_count, 0U);
  EXPECT_EQ(d.dropped_relationship_count, 0U);
  EXPECT_EQ(d.renumbered_part_count, 0U);
}

TEST(XlsbWriteDiagnostics, ANoteWithoutAUidIsWrittenOnEverySheet) {
  // A note without a uid takes the one Excel assigns on any sheet, so nothing is deferred.
  Workbook wb = OneSheetWorkbook();
  wb.add_sheet("Second");
  wb.add_sheet("Third");
  wb.sheet(2).mutable_comments().push_back(CellComment{0, 0, "Author", "Note"});
  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 0U);
  auto back = xlsb::read_xlsb(ByteSpan{result.value().bytes.data(), result.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  ASSERT_EQ(back.value().workbook.sheet(2).comments().size(), 1U);
  EXPECT_FALSE(back.value().workbook.sheet(2).comments()[0].uid.empty());
}

TEST(XlsbWriteDiagnostics, EnabledSheetProtectionIsWritten) {
  Workbook wb = OneSheetWorkbook();
  wb.sheet(0).mutable_protection().enabled = true;
  wb.sheet(0).mutable_protection().sheet = true;

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 0U);
  auto back = xlsb::read_xlsb(ByteSpan{result.value().bytes.data(), result.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_TRUE(back.value().workbook.sheet(0).protection().enabled);
}

TEST(XlsbWriteDiagnostics, WorkbookLockWindowsIsWritten) {
  Workbook wb = OneSheetWorkbook();
  wb.set_workbook_protection_xml("<workbookProtection lockStructure=\"1\" lockWindows=\"1\"/>");

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 0U);
  auto back = xlsb::read_xlsb(ByteSpan{result.value().bytes.data(), result.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_EQ(back.value().workbook.workbook_protection_xml(),
            "<workbookProtection lockStructure=\"1\" lockWindows=\"1\"/>");
}

TEST(XlsbWriteDiagnostics, NonAutoCalcModeIsWritten) {
  Workbook wb = OneSheetWorkbook();
  wb.set_calc_mode(Workbook::CalcMode::kManual);

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 0U);
  auto back = xlsb::read_xlsb(ByteSpan{result.value().bytes.data(), result.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_EQ(back.value().workbook.calc_mode(), Workbook::CalcMode::kManual);
}

TEST(XlsbWriteDiagnostics, EnabledIterativeCalcIsWritten) {
  Workbook wb = OneSheetWorkbook();
  IterativeOptions opts;
  opts.enabled = true;
  wb.set_iterative_options(opts);

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 0U);
  auto back = xlsb::read_xlsb(ByteSpan{result.value().bytes.data(), result.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  EXPECT_TRUE(back.value().workbook.iterative_options().enabled);
}

TEST(XlsbWriteDiagnostics, PivotTableWithNoSurvivingPassthroughPartCountsAsDeferred) {
  // No `xl/pivotTables/*.bin` / `xl/pivotCache/*.bin` passthrough part
  // exists (as when the source was `.xlsx`, whose pivot parts are plain
  // XML): the pivot table has no representable counterpart in the saved
  // package at all.
  Workbook wb = OneSheetWorkbook();
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(0U);
  wb.add_pivot_cache(std::move(cache));
  auto table = std::make_unique<pivot::PivotTable>();
  table->set_pivot_cache_id(0U);
  wb.sheet(0).add_pivot_table(std::move(table));

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 1U);
}

TEST(XlsbWriteDiagnostics, PivotTableWithASurvivingPassthroughPartIsNotCountedAsDeferred) {
  // A source `.xlsb`'s pivot `.bin` parts round-trip through passthrough
  // untouched (this writer has no pivot output to invalidate them with),
  // so the pivot table is not actually lost -- as long as the retained
  // bytes are still fresh against the model, which is what
  // `retained_origin` / `model_fingerprint` (set by the real XLSB reader
  // on load) tell the writer.
  Workbook wb = OneSheetWorkbook();
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(0U);
  wb.add_pivot_cache(std::move(cache));
  auto table = std::make_unique<pivot::PivotTable>();
  table->set_pivot_cache_id(0U);
  wb.sheet(0).add_pivot_table(std::move(table));
  PassthroughPart pivot_bin;
  pivot_bin.path = "xl/pivotTables/pivotTable1.bin";
  pivot_bin.bytes = {0x00};
  pivot_bin.retained_origin = PassthroughPart::RetainedOrigin::kPivotTable;
  pivot_bin.origin_sheet_index = 0;
  pivot_bin.origin_pivot_index = 0;
  pivot_bin.model_fingerprint = xlsb::current_retained_part_fingerprint(wb, pivot_bin);
  wb.set_default_content_types({DefaultContentType{"bin", "application/octet-stream"}});
  wb.set_passthrough_parts({std::move(pivot_bin)});

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 0U);
}

TEST(XlsbWriteDiagnostics, AStalePivotTablePassthroughPartIsNeverWritten) {
  // The counterpart of the test above: a retained pivot part whose
  // fingerprint predates a mutation to the pivot table it names is never
  // written. The group is encoded from the model instead; this hand-built one
  // has no cache the bridges can write, so it is left out and counted.
  Workbook wb = OneSheetWorkbook();
  auto cache = std::make_unique<pivot::PivotCache>();
  cache->set_cache_id(0U);
  wb.add_pivot_cache(std::move(cache));
  auto table = std::make_unique<pivot::PivotTable>();
  table->set_pivot_cache_id(0U);
  wb.sheet(0).add_pivot_table(std::move(table));
  PassthroughPart pivot_bin;
  pivot_bin.path = "xl/pivotTables/pivotTable1.bin";
  pivot_bin.bytes = {0x00};
  pivot_bin.retained_origin = PassthroughPart::RetainedOrigin::kPivotTable;
  pivot_bin.origin_sheet_index = 0;
  pivot_bin.origin_pivot_index = 0;
  pivot_bin.model_fingerprint = xlsb::current_retained_part_fingerprint(wb, pivot_bin);
  wb.sheet(0).mutable_pivot_tables()[0]->set_name("Renamed");
  wb.set_default_content_types({DefaultContentType{"bin", "application/octet-stream"}});
  wb.set_passthrough_parts({std::move(pivot_bin)});

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.deferred_feature_count, 1U);
  ZipReader zip;
  ASSERT_TRUE(zip.open(ByteSpan{result.value().bytes.data(), result.value().bytes.size()}));
  EXPECT_FALSE(zip.has_entry("xl/pivotTables/pivotTable1.bin"));
}

TEST(XlsbWriteDiagnostics, PassthroughPartCollidingWithAGeneratedPathIsCounted) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart stale;
  stale.path = "xl/workbook.bin";
  stale.content_type = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
  stale.bytes = {0x00};
  wb.set_passthrough_parts({std::move(stale)});

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
}

TEST(XlsbWriteDiagnostics, PassthroughPartCollidingWithAGeneratedPathInAnotherCaseIsCounted) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart stale;
  stale.path = "xl/Workbook.bin";
  stale.content_type = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
  stale.bytes = {0x00};
  wb.set_passthrough_parts({std::move(stale)});

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{result.value().bytes.data(), result.value().bytes.size()})));
  EXPECT_FALSE(zip.has_entry("xl/Workbook.bin"));
  EXPECT_TRUE(zip.has_entry("xl/workbook.bin"));
}

TEST(XlsbWriteDiagnostics, TwoPassthroughEntriesClaimingOnePathCountOneDrop) {
  // The second site inside the XLSB emission plan: a duplicate passthrough
  // path. The first entry wins, the second is dropped exactly once.
  Workbook wb = OneSheetWorkbook();
  PassthroughPart first;
  first.path = "xl/custom/keeper.bin";
  first.bytes = {0x01};
  PassthroughPart duplicate = first;
  duplicate.bytes = {0x02};
  wb.set_default_content_types({DefaultContentType{"bin", "application/octet-stream"}});
  wb.set_passthrough_parts({std::move(first), std::move(duplicate)});

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
}

TEST(XlsbWriteDiagnostics, TwoPassthroughPartsDifferingOnlyInCaseCountOneDrop) {
  Workbook wb = OneSheetWorkbook();
  PassthroughPart upper;
  upper.path = "xl/media/A.png";
  upper.content_type = "image/png";
  upper.bytes = {0x01};
  PassthroughPart lower = upper;
  lower.path = "xl/media/a.png";
  wb.set_passthrough_parts({std::move(upper), std::move(lower)});

  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_part_count, 1U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(ByteSpan{result.value().bytes.data(), result.value().bytes.size()})));
  EXPECT_NE(zip.has_entry("xl/media/A.png"), zip.has_entry("xl/media/a.png"));
}

TEST(XlsbWriteDiagnostics, EachRelationshipScopeDropsExactlyOne) {
  // Package, workbook and sheet scope each feed `dropped_relationship_count`.
  // Sheet scope has no OOXML counterpart, so it is the one that disappears
  // if the field is unified from the OOXML side alone.
  {
    Workbook wb = WorkbookLosingTheXlsbWorkbookPart();
    wb.set_unknown_package_rels({OrphanTo("xl/workbook.bin")});
    auto result = xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 1U) << "package scope";
  }
  {
    Workbook wb = WorkbookLosingTheXlsbWorkbookPart();
    wb.set_unknown_workbook_rels({OrphanTo("xl/workbook.bin")});
    auto result = xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 1U) << "workbook scope";
  }
  {
    Workbook wb = WorkbookLosingTheXlsbWorkbookPart();
    wb.sheet(0).set_unknown_relationships({OrphanTo("xl/workbook.bin")});
    auto result = xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
    EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 1U) << "sheet scope";
  }
  // A relationship to a part the package never had loses nothing, at any scope.
  Workbook wb = OneSheetWorkbook();
  wb.set_unknown_package_rels({OrphanTo("docProps/missing.xml")});
  wb.set_unknown_workbook_rels({OrphanTo("xl/missing.bin")});
  wb.sheet(0).set_unknown_relationships({OrphanTo("xl/drawings/missing.bin")});
  auto result = xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.dropped_relationship_count, 0U);
}

// ---------------------------------------------------------------------------
// Load counters
// ---------------------------------------------------------------------------

TEST(OoxmlReadDiagnostics, ConditionalFormatBlockWithAnUnusableSqrefIsCounted) {
  const pugi::xml_document doc = ParseWorksheet(
      "<worksheet>"
      "<conditionalFormatting><cfRule type=\"expression\" priority=\"1\"/></conditionalFormatting>"
      "<conditionalFormatting sqref=\"!!!\"><cfRule type=\"expression\" priority=\"2\"/></conditionalFormatting>"
      "<conditionalFormatting sqref=\"A1:A2\"><cfRule type=\"expression\" priority=\"3\"/></conditionalFormatting>"
      "</worksheet>");
  ReadDiagnostics d;
  auto cfs = read_conditional_formats(doc.child("worksheet"), &d);
  ASSERT_TRUE(static_cast<bool>(cfs));
  EXPECT_EQ(cfs.value().size(), 1U);
  EXPECT_EQ(d.skipped_feature_count, 2U);
  EXPECT_EQ(d.unknown_content_type_count, 0U);
}

// `skipped_feature_count` is fed from eight distinct call sites (two in the
// CF reader, six in the sheet-overlay readers). Each has to contribute
// exactly one per dropped entry: a site that counts twice, or a site that
// forgets, is invisible to any test that only checks "greater than zero".
TEST(OoxmlReadDiagnostics, EachOverlaySkipSiteCountsExactlyOne) {
  struct Case {
    const char* what;
    const char* sheet_xml;
  };
  const Case merge_cases[] = {
      {"merge ref missing", "<worksheet><mergeCells><mergeCell ref=\"\"/></mergeCells></worksheet>"},
      {"merge ref unparseable", "<worksheet><mergeCells><mergeCell ref=\"nope\"/></mergeCells></worksheet>"},
  };
  for (const Case& c : merge_cases) {
    ReadDiagnostics d;
    const pugi::xml_document doc = ParseWorksheet(c.sheet_xml);
    auto merges = read_merges(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(merges)) << c.what;
    EXPECT_TRUE(merges.value().empty()) << c.what;
    EXPECT_EQ(d.skipped_feature_count, 1U) << c.what;
  }

  const Case hyperlink_cases[] = {
      {"hyperlink ref missing", "<worksheet><hyperlinks><hyperlink ref=\"\"/></hyperlinks></worksheet>"},
      {"hyperlink ref unparseable", "<worksheet><hyperlinks><hyperlink ref=\"nope\"/></hyperlinks></worksheet>"},
  };
  for (const Case& c : hyperlink_cases) {
    ReadDiagnostics d;
    const pugi::xml_document doc = ParseWorksheet(c.sheet_xml);
    auto links = read_hyperlinks(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(links)) << c.what;
    EXPECT_TRUE(links.value().empty()) << c.what;
    EXPECT_EQ(d.skipped_feature_count, 1U) << c.what;
  }

  const Case validation_cases[] = {
      {"validation sqref missing",
       "<worksheet><dataValidations><dataValidation sqref=\"\"/></dataValidations></worksheet>"},
      {"validation sqref unparseable",
       "<worksheet><dataValidations><dataValidation sqref=\"nope\"/></dataValidations></worksheet>"},
  };
  for (const Case& c : validation_cases) {
    ReadDiagnostics d;
    const pugi::xml_document doc = ParseWorksheet(c.sheet_xml);
    auto validations = read_data_validations(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(validations)) << c.what;
    EXPECT_TRUE(validations.value().empty()) << c.what;
    EXPECT_EQ(d.skipped_feature_count, 1U) << c.what;
  }

  const Case cf_cases[] = {
      {"cf sqref missing",
       "<worksheet><conditionalFormatting><cfRule type=\"expression\" priority=\"1\"/>"
       "</conditionalFormatting></worksheet>"},
      {"cf sqref unparseable",
       "<worksheet><conditionalFormatting sqref=\"!!!\"><cfRule type=\"expression\" priority=\"1\"/>"
       "</conditionalFormatting></worksheet>"},
  };
  for (const Case& c : cf_cases) {
    ReadDiagnostics d;
    const pugi::xml_document doc = ParseWorksheet(c.sheet_xml);
    auto cfs = read_conditional_formats(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(cfs)) << c.what;
    EXPECT_TRUE(cfs.value().empty()) << c.what;
    EXPECT_EQ(d.skipped_feature_count, 1U) << c.what;
  }
}

TEST(OoxmlReadDiagnostics, OneSinkAccumulatesAcrossEveryOverlayReader) {
  // The per-site counts above only add up if the reader threads one sink
  // through all of them.
  ReadDiagnostics d;
  {
    const pugi::xml_document doc = ParseWorksheet(
        "<worksheet><mergeCells><mergeCell ref=\"\"/><mergeCell ref=\"nope\"/>"
        "<mergeCell ref=\"A1:B2\"/></mergeCells></worksheet>");
    auto merges = read_merges(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(merges));
    EXPECT_EQ(merges.value().size(), 1U);
  }
  {
    const pugi::xml_document doc =
        ParseWorksheet("<worksheet><hyperlinks><hyperlink ref=\"\"/></hyperlinks></worksheet>");
    auto links = read_hyperlinks(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(links));
    EXPECT_TRUE(links.value().empty());
  }
  {
    const pugi::xml_document doc =
        ParseWorksheet("<worksheet><dataValidations><dataValidation sqref=\"\"/></dataValidations></worksheet>");
    auto validations = read_data_validations(doc.child("worksheet"), &d);
    ASSERT_TRUE(static_cast<bool>(validations));
    EXPECT_TRUE(validations.value().empty());
  }
  EXPECT_EQ(d.skipped_feature_count, 4U);
}

TEST(OoxmlReadDiagnostics, CleanPackageReportsNothingSkipped) {
  const std::string content_types = test::OoxmlContentTypes(test::kXlsxWorkbookContentType);
  const std::vector<std::uint8_t> bytes = test::BuildOoxmlPackage(
      content_types,
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/>"
      "<mergeCells><mergeCell ref=\"A1:B2\"/></mergeCells></worksheet>");
  auto result = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.skipped_feature_count, 0U);
  EXPECT_EQ(result.value().diagnostics.unknown_content_type_count, 0U);
  EXPECT_EQ(result.value().workbook.sheet(0).merges().size(), 1U);
}

TEST(OoxmlReadDiagnostics, SkippedOverlayEntriesReachTheReadResult) {
  // Per-reader counters only matter if `read_ooxml` threads one sink
  // through every sheet reader, so drive one bad entry per overlay kind.
  const std::string content_types = test::OoxmlContentTypes(test::kXlsxWorkbookContentType);
  const std::vector<std::uint8_t> bytes = test::BuildOoxmlPackage(
      content_types,
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/>"
      "<mergeCells><mergeCell ref=\"nope\"/></mergeCells>"
      "<hyperlinks><hyperlink ref=\"\"/></hyperlinks>"
      "<conditionalFormatting><cfRule type=\"expression\" priority=\"1\"/></conditionalFormatting>"
      "<dataValidations><dataValidation sqref=\"\"/></dataValidations>"
      "</worksheet>");
  auto result = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.skipped_feature_count, 4U);
  EXPECT_TRUE(result.value().workbook.sheet(0).merges().empty());
}

TEST(OoxmlReadDiagnostics, UnrecognisedWorkbookContentTypeReachesTheReadResult) {
  const std::string content_types = test::OoxmlContentTypes("application/vnd.bogus.foo+xml");
  const std::vector<std::uint8_t> bytes = test::BuildOoxmlPackage(content_types, test::kEmptySheetXml);
  auto result = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.unknown_content_type_count, 1U);
  EXPECT_EQ(result.value().diagnostics.skipped_feature_count, 0U);
}

/// `xl/workbook.xml` of an .xlsx write of `wb`.
std::string SavedWorkbookXml(const Workbook& wb) {
  auto bytes = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  if (!bytes) {
    return {};
  }
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(ByteSpan{bytes.value().data(), bytes.value().size()})));
  auto part = zip.read_entry("xl/workbook.xml");
  EXPECT_TRUE(static_cast<bool>(part));
  return part ? std::string(part.value().begin(), part.value().end()) : std::string();
}

/// A package whose workbook holds `<definedName name="_xlpm.A" hidden="1" xlm="1">`, with a macro sheet beside the
/// worksheet when `with_macro_sheet`.
std::vector<std::uint8_t> PackageWithMacroFlaggedName(bool with_macro_sheet) {
  std::string content_types = test::OoxmlContentTypes(test::kXlsxWorkbookContentType);
  std::string workbook_xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
      "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
      "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/>";
  std::string rels(test::kOneSheetWorkbookRels);
  if (with_macro_sheet) {
    content_types.insert(content_types.rfind("</Types>"),
                         "<Override PartName=\"/xl/macrosheets/sheet1.xml\" "
                         "ContentType=\"application/vnd.ms-excel.macrosheet+xml\"/>");
    workbook_xml.append("<sheet name=\"Macro1\" sheetId=\"2\" r:id=\"rId2\"/>");
    rels.insert(rels.rfind("</Relationships>"),
                "<Relationship Id=\"rId2\" "
                "Type=\"http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet\" "
                "Target=\"macrosheets/sheet1.xml\"/>");
  }
  workbook_xml.append(
      "</sheets><definedNames><definedName name=\"_xlpm.A\" hidden=\"1\" xlm=\"1\">#NAME?</definedName>"
      "</definedNames></workbook>");
  constexpr std::string_view kMacroSheet =
      "<xm:macrosheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><sheetData/></xm:macrosheet>";
  std::vector<std::pair<const char*, std::string_view>> extra;
  if (with_macro_sheet) {
    extra.emplace_back("xl/macrosheets/sheet1.xml", kMacroSheet);
  }
  return test::BuildOoxmlPackage(content_types, test::kEmptySheetXml, workbook_xml, rels, extra);
}

// Excel refuses to open a book that holds a name flagged xlm="1" and no macro sheet. The load drops the flag and
// keeps the name, so the save writes a book Excel opens.
TEST(OoxmlReadDiagnostics, MacroNameFlagWithoutAMacroSheetLeavesAtLoad) {
  const std::vector<std::uint8_t> bytes = PackageWithMacroFlaggedName(/*with_macro_sheet=*/false);
  auto result = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.skipped_feature_count, 1U);
  const std::string saved = SavedWorkbookXml(result.value().workbook);
  EXPECT_NE(saved.find("name=\"_xlpm.A\""), std::string::npos) << saved;
  EXPECT_EQ(saved.find("xlm="), std::string::npos) << saved;
}

TEST(OoxmlReadDiagnostics, MacroNameFlagBesideAMacroSheetIsKept) {
  const std::vector<std::uint8_t> bytes = PackageWithMacroFlaggedName(/*with_macro_sheet=*/true);
  auto result = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().diagnostics.skipped_feature_count, 0U);
  const std::string saved = SavedWorkbookXml(result.value().workbook);
  EXPECT_NE(saved.find("xlm=\"1\""), std::string::npos) << saved;
}

}  // namespace
}  // namespace io
}  // namespace formulon
