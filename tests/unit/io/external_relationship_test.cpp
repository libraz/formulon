// An External relationship names no package part. One of a type the
// readers resolve to a part reads exactly as an internal one whose part
// the package does not carry: each pair below loads the same package
// twice, once with the External relationship and once with an internal
// one naming a missing part, and expects the same outcome.

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "external_link.h"
#include "gtest/gtest.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml_defs.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "utils/error.h"
#include "workbook.h"
#include "xlsb/reader_test_helpers.h"

namespace formulon {
namespace io {
namespace {

constexpr std::string_view kRelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
// Escapes the package from every part directory, so resolving it as an internal target is refused.
constexpr std::string_view kExternalTarget = "../../../../share/part.xml";

using PackagePair = std::pair<std::vector<std::uint8_t>, std::vector<std::uint8_t>>;

std::string Type(std::string_view name) {
  return std::string(kRelNs) + std::string(name);
}

std::string Rels(std::string_view body) {
  return std::string(
             "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
             "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">") +
         std::string(body) + "</Relationships>";
}

std::string Rel(std::string_view id, std::string_view type, std::string_view target, bool external) {
  std::string out = "<Relationship Id=\"" + std::string(id) + "\" Type=\"" + std::string(type) + "\" Target=\"" +
                    std::string(target) + "\"";
  out += external ? " TargetMode=\"External\"/>" : "/>";
  return out;
}

/// The one-sheet workbook relationships plus `extra`.
std::string WorkbookRels(std::string_view extra) {
  return Rels(Rel("rId1", Type("worksheet"), "worksheets/sheet1.xml", false) + std::string(extra));
}

std::string WorkbookXml(std::string_view after_sheets) {
  return std::string(
             "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
             "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
             "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>") +
         std::string(after_sheets) + "</workbook>";
}

struct PackageSpec {
  std::string workbook_rels;
  std::string workbook_xml = std::string(test::kOneSheetWorkbookXml);
  std::string sheet_xml = std::string(test::kEmptySheetXml);
  std::vector<std::pair<const char*, std::string>> extra;
};

std::vector<std::uint8_t> Build(const PackageSpec& spec) {
  std::vector<std::pair<const char*, std::string_view>> extra;
  for (const auto& [path, body] : spec.extra) {
    extra.emplace_back(path, body);
  }
  return test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), spec.sheet_xml,
                                 spec.workbook_xml, spec.workbook_rels, extra);
}

/// Builds the package twice from `make(target, external)`: once with `kExternalTarget` External, once with
/// `internal_target` internal.
template <typename Make>
PackagePair Pair(Make make, std::string_view internal_target) {
  return {Build(make(kExternalTarget, true)), Build(make(internal_target, false))};
}

Expected<OoxmlReadResult, Error> Load(const std::vector<std::uint8_t>& bytes) {
  return read_ooxml(ByteSpan{bytes.data(), bytes.size()});
}

/// The context up to its last `key=`, without the path the key names.
std::string ContextKey(const std::string& context) {
  return context.substr(0, context.rfind('='));
}

void ExpectSameRefusal(const PackagePair& pair, FormulonErrorCode code, std::string_view message) {
  auto external = Load(pair.first);
  auto internal = Load(pair.second);
  ASSERT_FALSE(static_cast<bool>(internal));
  ASSERT_FALSE(static_cast<bool>(external));
  EXPECT_EQ(internal.error().code, code);
  EXPECT_EQ(internal.error().message(), message);
  EXPECT_EQ(external.error().code, internal.error().code);
  EXPECT_EQ(external.error().message(), internal.error().message());
  EXPECT_EQ(ContextKey(external.error().context()), ContextKey(internal.error().context()));
}

std::string SavedPart(const Workbook& wb, std::string_view path) {
  auto bytes = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes));
  if (!bytes) {
    return {};
  }
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(ByteSpan{bytes.value().data(), bytes.value().size()})));
  auto part = zip.read_entry(path);
  return part ? std::string(part.value().begin(), part.value().end()) : std::string("<absent>");
}

/// Both load, and every part in `paths` saves the same.
void ExpectSameSave(const PackagePair& pair, const std::vector<std::string_view>& paths) {
  auto external = Load(pair.first);
  auto internal = Load(pair.second);
  ASSERT_TRUE(static_cast<bool>(internal)) << internal.error().message();
  ASSERT_TRUE(static_cast<bool>(external)) << external.error().message() << " | " << external.error().context();
  EXPECT_EQ(external.value().workbook.sheet(0).unknown_relationships().size(),
            internal.value().workbook.sheet(0).unknown_relationships().size());
  for (std::string_view path : paths) {
    EXPECT_EQ(SavedPart(external.value().workbook, path), SavedPart(internal.value().workbook, path)) << path;
  }
}

TEST(ExternalRelationship, WorksheetReadsAsAMissingSheetPart) {
  ExpectSameRefusal(Pair(
                        [](std::string_view target, bool external) {
                          PackageSpec spec;
                          spec.workbook_rels = Rels(Rel("rId1", Type("worksheet"), target, external));
                          return spec;
                        },
                        "worksheets/missing.xml"),
                    FormulonErrorCode::kIoSheetCorrupt, "sheet part missing from package");
}

TEST(ExternalRelationship, ChartsheetReadsAsAMissingOpaqueSheetPart) {
  ExpectSameRefusal(Pair(
                        [](std::string_view target, bool external) {
                          PackageSpec spec;
                          spec.workbook_rels = Rels(Rel("rId1", Type("chartsheet"), target, external));
                          return spec;
                        },
                        "chartsheets/missing.xml"),
                    FormulonErrorCode::kIoSheetCorrupt, "opaque sheet part missing from package");
}

// Excel opens a book whose styles or shared-strings relationship is External, and its save writes the generated
// part with no External relationship. A relationship naming a part the package lacks reads the same.
TEST(ExternalRelationship, SharedStringsAndStylesReadAsMissingParts) {
  for (std::string_view type : {"sharedStrings", "styles"}) {
    SCOPED_TRACE(std::string(type));
    const PackagePair pair = Pair(
        [type](std::string_view target, bool external) {
          PackageSpec spec;
          spec.workbook_rels = WorkbookRels(Rel("rId9", Type(type), target, external));
          return spec;
        },
        "missing.xml");
    ExpectSameSave(pair,
                   {"xl/_rels/workbook.xml.rels", "[Content_Types].xml", "xl/styles.xml", "xl/sharedStrings.xml"});
    auto external = Load(pair.first);
    ASSERT_TRUE(static_cast<bool>(external)) << external.error().message();
    const std::string rels = SavedPart(external.value().workbook, "xl/_rels/workbook.xml.rels");
    EXPECT_EQ(rels.find("External"), std::string::npos) << rels;
    EXPECT_NE(SavedPart(external.value().workbook, "xl/styles.xml"), "<absent>");
  }
}

TEST(ExternalRelationship, RebuiltPartsReadAsMissingParts) {
  for (std::string_view type : {"calcChain", "volatileDependencies"}) {
    SCOPED_TRACE(std::string(type));
    ExpectSameSave(Pair(
                       [type](std::string_view target, bool external) {
                         PackageSpec spec;
                         spec.workbook_rels = WorkbookRels(Rel("rId9", Type(type), target, external));
                         return spec;
                       },
                       "missing.xml"),
                   {"xl/_rels/workbook.xml.rels", "[Content_Types].xml"});
  }
}

TEST(ExternalRelationship, PivotCacheDefinitionReadsAsAMissingPart) {
  ExpectSameRefusal(
      Pair(
          [](std::string_view target, bool external) {
            PackageSpec spec;
            spec.workbook_rels = WorkbookRels(Rel("rId9", Type("pivotCacheDefinition"), target, external));
            spec.workbook_xml = WorkbookXml("<pivotCaches><pivotCache cacheId=\"1\" r:id=\"rId9\"/></pivotCaches>");
            return spec;
          },
          "pivotCache/missing.xml"),
      FormulonErrorCode::kIoRelationshipBroken, "pivotCacheDefinition: rel target missing from package");
}

TEST(ExternalRelationship, PivotCacheRecordsReadAsAMissingPart) {
  ExpectSameRefusal(
      Pair(
          [](std::string_view target, bool external) {
            PackageSpec spec;
            spec.workbook_rels =
                WorkbookRels(Rel("rId9", Type("pivotCacheDefinition"), "pivotCache/pivotCacheDefinition1.xml", false));
            spec.workbook_xml = WorkbookXml("<pivotCaches><pivotCache cacheId=\"1\" r:id=\"rId9\"/></pivotCaches>");
            spec.extra = {
                {"xl/pivotCache/pivotCacheDefinition1.xml",
                 "<pivotCacheDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>"},
                {"xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
                 Rels(Rel("rId1", Type("pivotCacheRecords"), target, external))},
            };
            return spec;
          },
          "missing.xml"),
      FormulonErrorCode::kIoRelationshipBroken, "pivotCacheRecords: rel target missing from package");
}

TEST(ExternalRelationship, ExternalLinkReadsAsAMissingPart) {
  const PackagePair pair = Pair(
      [](std::string_view target, bool external) {
        PackageSpec spec;
        spec.workbook_rels = WorkbookRels(Rel("rId9", Type("externalLink"), target, external));
        spec.workbook_xml = WorkbookXml("<externalReferences><externalReference r:id=\"rId9\"/></externalReferences>");
        return spec;
      },
      "externalLinks/externalLink1.xml");
  auto external = Load(pair.first);
  auto internal = Load(pair.second);
  ASSERT_TRUE(static_cast<bool>(internal)) << internal.error().message();
  ASSERT_TRUE(static_cast<bool>(external)) << external.error().message() << " | " << external.error().context();
  const std::vector<ExternalLinkRecord>& external_links = external.value().workbook.external_links();
  const std::vector<ExternalLinkRecord>& internal_links = internal.value().workbook.external_links();
  ASSERT_EQ(external_links.size(), 1U);
  ASSERT_EQ(internal_links.size(), 1U);
  EXPECT_EQ(external_links[0].kind, internal_links[0].kind);
  EXPECT_EQ(external_links[0].rel_id, internal_links[0].rel_id);
  EXPECT_EQ(external_links[0].index, internal_links[0].index);
  // An External target has no package path to keep.
  EXPECT_TRUE(external_links[0].part_path.empty());
  ExpectSameSave(pair, {"xl/_rels/workbook.xml.rels", "xl/externalLinks/externalLink1.xml",
                        "xl/externalLinks/_rels/externalLink1.xml.rels"});
}

PackageSpec SheetRelsSpec(std::string_view sheet_rels, std::string_view sheet_body = "<sheetData/>") {
  PackageSpec spec;
  spec.workbook_rels = WorkbookRels("");
  spec.sheet_xml = std::string(
                       "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
                       "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">") +
                   std::string(sheet_body) + "</worksheet>";
  spec.extra = {{"xl/worksheets/_rels/sheet1.xml.rels", Rels(sheet_rels)}};
  return spec;
}

TEST(ExternalRelationship, TableAndPivotTableReadAsMissingParts) {
  ExpectSameRefusal(Pair([](std::string_view target,
                            bool external) { return SheetRelsSpec(Rel("rId1", Type("table"), target, external)); },
                         "../tables/missing.xml"),
                    FormulonErrorCode::kIoRelationshipBroken, "table: rel target missing from package");
  ExpectSameRefusal(Pair([](std::string_view target,
                            bool external) { return SheetRelsSpec(Rel("rId1", Type("pivotTable"), target, external)); },
                         "../pivotTables/missing.xml"),
                    FormulonErrorCode::kIoRelationshipBroken, "pivotTable: rel target missing from package");
}

TEST(ExternalRelationship, SheetAuxiliaryPartsReadAsMissingParts) {
  struct Case {
    std::string_view type;
    std::string_view body;
  };
  const Case cases[] = {
      {kRelComments, "<sheetData/>"},
      {kRelThreadedComment, "<sheetData/>"},
      {kRelVmlDrawing, "<sheetData/><legacyDrawing r:id=\"rId1\"/>"},
      {kRelDrawing, "<sheetData/><drawing r:id=\"rId1\"/>"},
      {kRelPrinterSettings, "<sheetData/><pageSetup orientation=\"landscape\" r:id=\"rId1\"/>"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.type));
    ExpectSameSave(Pair([&c](std::string_view target,
                             bool external) { return SheetRelsSpec(Rel("rId1", c.type, target, external), c.body); },
                        "../missing/part.xml"),
                   {"xl/worksheets/sheet1.xml", "xl/worksheets/_rels/sheet1.xml.rels", "[Content_Types].xml"});
  }
}

TEST(ExternalRelationship, TargetSpellingAPackagePartIsNotRead) {
  PackageSpec spec;
  spec.workbook_rels = WorkbookRels(Rel("rId9", Type("styles"), "styles.xml", true));
  spec.extra = {{"xl/styles.xml",
                 "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><numFmts count=\"1\">"
                 "<numFmt numFmtId=\"200\" formatCode=\"0.000\"/></numFmts></styleSheet>"}};
  auto loaded = Load(Build(spec));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  for (const auto& fmt : loaded.value().workbook.styles().num_fmts) {
    EXPECT_NE(fmt.id, 200U);
  }
  // The part at the styles path is consumed, as it is when no relationship names it, so nothing is kept to drop.
  auto saved = write_ooxml_with_result(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_EQ(saved.value().diagnostics.dropped_part_count, 0U);
  const std::string styles = SavedPart(loaded.value().workbook, "xl/styles.xml");
  EXPECT_NE(styles, "<absent>");
  EXPECT_EQ(styles.find("numFmtId=\"200\""), std::string::npos) << styles;
  const std::string rels = SavedPart(loaded.value().workbook, "xl/_rels/workbook.xml.rels");
  EXPECT_EQ(rels.find("External"), std::string::npos) << rels;
}

TEST(ExternalRelationship, OfficeDocumentIsNoWorkbookPart) {
  const std::string rels =
      Rels(Rel("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
               "xl/workbook.xml", true));
  auto path = ooxml::resolve_office_document_path(std::vector<std::uint8_t>(rels.begin(), rels.end()));
  ASSERT_FALSE(static_cast<bool>(path));
  EXPECT_EQ(path.error().code, FormulonErrorCode::kIoRelationshipBroken);
  EXPECT_EQ(path.error().message(), "package-level rels: no OfficeDocument relationship found");
}

TEST(ExternalRelationship, InternalTargetEscapingThePackageIsStillRefused) {
  PackageSpec spec;
  spec.workbook_rels = WorkbookRels(Rel("rId9", Type("styles"), kExternalTarget, false));
  auto loaded = Load(Build(spec));
  ASSERT_FALSE(static_cast<bool>(loaded));
  EXPECT_EQ(loaded.error().code, FormulonErrorCode::kIoZipSlip);
}

TEST(ExternalRelationship, UnmodelledTypeKeepsItsTargetAsWritten) {
  auto loaded = Load(Build(SheetRelsSpec(Rel("rId1", "urn:example:custom", "../../share/doc.xlsx", true))));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  EXPECT_NE(SavedPart(loaded.value().workbook, "xl/worksheets/_rels/sheet1.xml.rels")
                .find("Type=\"urn:example:custom\" Target=\"../../share/doc.xlsx\" TargetMode=\"External\""),
            std::string::npos);
}

namespace xlsb_package = xlsb::reader_test_support;

/// A two-sheet binary workbook whose second sheet relationship is `sheet2_rel`, plus `extra_rels`.
std::vector<std::uint8_t> XlsbPackage(std::string_view sheet2_rel, std::string_view extra_rels) {
  const std::string workbook_rels = Rels(Rel("rIdSheet1", Type("worksheet"), "worksheets/sheet1.bin", false) +
                                         std::string(sheet2_rel) + std::string(extra_rels));
  std::vector<xlsb_package::PartFile> parts;
  parts.push_back({"[Content_Types].xml", xlsb_package::StringToBytes(xlsb_package::ContentTypesXml())});
  parts.push_back({"_rels/.rels", xlsb_package::StringToBytes(xlsb_package::PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", xlsb_package::StringToBytes(workbook_rels)});
  parts.push_back({"xl/workbook.bin", xlsb_package::WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", xlsb_package::SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", xlsb_package::SheetBinReal(2.0)});
  return xlsb_package::BuildZip(parts);
}

const std::string& XlsbSheet2() {
  static const std::string rel = Rel("rIdSheet2", Type("worksheet"), "worksheets/sheet2.bin", false);
  return rel;
}

TEST(ExternalRelationship, XlsbWorkbookPartsReadAsMissingParts) {
  for (std::string_view type : {"sharedStrings", "styles", "calcChain"}) {
    SCOPED_TRACE(std::string(type));
    const std::vector<std::uint8_t> external_bytes =
        XlsbPackage(XlsbSheet2(), Rel("rId9", Type(type), kExternalTarget, true));
    const std::vector<std::uint8_t> internal_bytes =
        XlsbPackage(XlsbSheet2(), Rel("rId9", Type(type), "missing.bin", false));
    auto external = xlsb::read_xlsb(ByteSpan{external_bytes.data(), external_bytes.size()});
    auto internal = xlsb::read_xlsb(ByteSpan{internal_bytes.data(), internal_bytes.size()});
    ASSERT_TRUE(static_cast<bool>(internal)) << internal.error().message();
    ASSERT_TRUE(static_cast<bool>(external)) << external.error().message() << " | " << external.error().context();
    EXPECT_EQ(external.value().workbook.passthrough_parts().size(),
              internal.value().workbook.passthrough_parts().size());
  }
}

TEST(ExternalRelationship, XlsbWorksheetReadsAsAMissingSheetPart) {
  const std::vector<std::uint8_t> external_bytes =
      XlsbPackage(Rel("rIdSheet2", Type("worksheet"), kExternalTarget, true), "");
  const std::vector<std::uint8_t> internal_bytes =
      XlsbPackage(Rel("rIdSheet2", Type("worksheet"), "worksheets/missing.bin", false), "");
  auto external = xlsb::read_xlsb(ByteSpan{external_bytes.data(), external_bytes.size()});
  auto internal = xlsb::read_xlsb(ByteSpan{internal_bytes.data(), internal_bytes.size()});
  ASSERT_FALSE(static_cast<bool>(internal));
  ASSERT_FALSE(static_cast<bool>(external));
  EXPECT_EQ(internal.error().code, FormulonErrorCode::kIoXlsbCorrupt);
  EXPECT_EQ(external.error().code, internal.error().code);
  EXPECT_EQ(external.error().message(), internal.error().message());
  EXPECT_EQ(ContextKey(external.error().context()), ContextKey(internal.error().context()));
}

}  // namespace
}  // namespace io
}  // namespace formulon
