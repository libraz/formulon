//
// Shared OOXML schema constants used by the reader and writer.
// Only the namespace and relationship type URIs that more than one reader / writer
// (OOXML or XLSB) needs are hoisted here, plus the XLSB workbook content types
// shared by format detection and the XLSB reader. Content-type strings needed by
// exactly one side (e.g. the writer-only `kCtComments`) stay in
// the consuming `.cpp` so this header tracks the minimum shared surface.
//
// Header-only, `<string_view>`-only, `inline constexpr` — no
// translation unit needed. Lives under `io/` because no module
// outside `io/` consumes the OOXML relationship vocabulary. Symbols
// live directly in `formulon::io` to match the sibling-header style
// used by `workbook_kind.h` and `passthrough_part.h`, which keeps
// reader / writer call sites unqualified.
//
// Schema reference: ECMA-376 Part 1 §11.3 (Relationships) and
// §15 (SpreadsheetML content types).

#ifndef FORMULON_IO_OOXML_DEFS_H_
#define FORMULON_IO_OOXML_DEFS_H_

#include <string_view>

namespace formulon {
namespace io {

/// Package-level relationships part.
inline constexpr std::string_view kPackageRelsPath = "_rels/.rels";

// XML namespace URIs shared by several readers / writers.

inline constexpr std::string_view kNsSpreadsheetMl = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
inline constexpr std::string_view kNsOfficeRelationships =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
inline constexpr std::string_view kNsPackageRelationships =
    "http://schemas.openxmlformats.org/package/2006/relationships";
inline constexpr std::string_view kNsMarkupCompat = "http://schemas.openxmlformats.org/markup-compatibility/2006";
inline constexpr std::string_view kNsX14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
inline constexpr std::string_view kNsX15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
inline constexpr std::string_view kNsX15ac = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac";
// The workbook <extLst> ext carrying the Compatibility Version stamp.
inline constexpr std::string_view kNsWorkbookCompatibilityVersion =
    "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
inline constexpr std::string_view kCompatibilityVersionExtUri = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
inline constexpr std::string_view kNsCalcFeatures =
    "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";
inline constexpr std::string_view kCalcFeaturesExtUri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}";
// The workbook <extLst> ext listing the pivot caches only slicers and timelines use.
inline constexpr std::string_view kPivotCachesExtUri = "{876F7934-8845-4945-9796-88D515C7AA90}";
inline constexpr std::string_view kNsExcelMain = "http://schemas.microsoft.com/office/excel/2006/main";
inline constexpr std::string_view kNsContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
inline constexpr std::string_view kNsXr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
inline constexpr std::string_view kNsXr2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2";
inline constexpr std::string_view kNsXxl21 = "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021";
inline constexpr std::string_view kNsDynamicArray =
    "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
inline constexpr std::string_view kNsRichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
inline constexpr std::string_view kNsXr3 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3";
inline constexpr std::string_view kNsVml = "urn:schemas-microsoft-com:vml";
inline constexpr std::string_view kNsVmlOffice = "urn:schemas-microsoft-com:office:office";
inline constexpr std::string_view kNsVmlExcel = "urn:schemas-microsoft-com:office:excel";

/// A namespace and the prefix Excel writes it under. A part is read in this
/// spelling whatever prefixes its producer chose: the DOM is rewritten by
/// `canonicalize_namespace_prefixes`, the sheet scanner maps as it tokenises.
struct CanonicalPrefix {
  std::string_view uri;
  std::string_view prefix;
};

/// The namespaces readers name by prefix. A part's own default namespace is
/// given by its reader rather than listed, since it varies by part.
inline constexpr CanonicalPrefix kCanonicalPrefixes[] = {
    {kNsOfficeRelationships, "r"},
    {kNsMarkupCompat, "mc"},
    {kNsX14, "x14"},
    {kNsExcelMain, "xm"},
    {kNsXr, "xr"},
    {kNsXr2, "xr2"},
    {kNsXr3, "xr3"},
    {kNsXxl21, "xxl21"},
};

/// True when `default_uri` is non-empty and `uri` equals it, or `uri` is
/// listed in `kCanonicalPrefixes`; `*prefix` is then the spelling it is read
/// under (empty for the default namespace).
constexpr bool find_canonical_prefix(std::string_view uri, std::string_view default_uri, std::string_view* prefix) {
  if (!default_uri.empty() && uri == default_uri) {
    *prefix = {};
    return true;
  }
  for (const CanonicalPrefix& entry : kCanonicalPrefixes) {
    if (entry.uri == uri) {
      *prefix = entry.prefix;
      return true;
    }
  }
  return false;
}

/// True when `prefix` is the canonical spelling of a listed namespace.
constexpr bool is_canonical_prefix(std::string_view prefix) {
  for (const CanonicalPrefix& entry : kCanonicalPrefixes) {
    if (entry.prefix == prefix) {
      return true;
    }
  }
  return false;
}

// Relationship type URIs used by Excel-produced packages. The values
// are the canonical ECMA-376 strings; comparison is case-sensitive and
// must remain byte-identical to what Excel emits.

inline constexpr std::string_view kRelOfficeDocument =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
inline constexpr std::string_view kRelWorksheet =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
inline constexpr std::string_view kRelSharedStrings =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
inline constexpr std::string_view kRelStyles =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
inline constexpr std::string_view kRelTable =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
inline constexpr std::string_view kRelPivotCacheDefinition =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition";
inline constexpr std::string_view kRelPivotCacheRecords =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords";
/// Excel's records relationship for a cache holding rich values; the part has the pivotCacheRecords schema.
inline constexpr std::string_view kRelRichPivotRecords =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/richPivotRecords";
inline constexpr std::string_view kRelPivotTable =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable";
inline constexpr std::string_view kRelHyperlink =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
inline constexpr std::string_view kRelComments =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
inline constexpr std::string_view kRelVmlDrawing =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
inline constexpr std::string_view kRelDrawing =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
inline constexpr std::string_view kRelChart =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
inline constexpr std::string_view kRelPrinterSettings =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings";
inline constexpr std::string_view kRelExternalLink =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
inline constexpr std::string_view kRelExternalLinkPath =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
inline constexpr std::string_view kRelExternalLinkPathMissing =
    "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing";
inline constexpr std::string_view kRelOleLink =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleLink";
inline constexpr std::string_view kRelDdeLink =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ddeLink";
inline constexpr std::string_view kRelThreadedComment =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
inline constexpr std::string_view kRelBinaryIndex =
    "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex";
inline constexpr std::string_view kRelPerson = "http://schemas.microsoft.com/office/2017/10/relationships/person";
inline constexpr std::string_view kRelTheme =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
inline constexpr std::string_view kRelSheetMetadata =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
inline constexpr std::string_view kRelCalcChain =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain";
inline constexpr std::string_view kRelVolatileDependencies =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/volatileDependencies";
inline constexpr std::string_view kCalcChainXmlPath = "xl/calcChain.xml";
inline constexpr std::string_view kCalcChainBinPath = "xl/calcChain.bin";
inline constexpr std::string_view kVolatileDependenciesXmlPath = "xl/volatileDependencies.xml";
inline constexpr std::string_view kVolatileDependenciesBinPath = "xl/volatileDependencies.bin";
/// A worksheet's `.xlsb` binary index, `xl/worksheets/binaryIndex<N>.bin`.
inline bool is_binary_index_part(std::string_view path) noexcept {
  constexpr std::string_view kPrefix = "xl/worksheets/binaryIndex";
  return path.size() > kPrefix.size() && path.compare(0, kPrefix.size(), kPrefix) == 0;
}
/// A part Excel rebuilds when absent and that goes stale with any edit: each container's calculation chain and volatile
/// dependencies, and a worksheet's binary index. Neither writer writes one, whoever supplied it.
inline bool is_excel_rebuilt_part(std::string_view path) noexcept {
  return path == kCalcChainXmlPath || path == kCalcChainBinPath || path == kVolatileDependenciesXmlPath ||
         path == kVolatileDependenciesBinPath || is_binary_index_part(path);
}
inline constexpr std::string_view kRelRdRichValue =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue";
inline constexpr std::string_view kRelRdRichValueStructure =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure";
inline constexpr std::string_view kRelRdRichValueTypes =
    "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";
inline constexpr std::string_view kRelCoreProperties =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
inline constexpr std::string_view kRelExtendedProperties =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
inline constexpr std::string_view kRelCustomProperties =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";

// Content types of the package-level parts both container writers declare as
// `<Default>` entries.
inline constexpr std::string_view kCtPackageRels = "application/vnd.openxmlformats-package.relationships+xml";
inline constexpr std::string_view kCtXml = "application/xml";

// XLSB workbook content types ([Content_Types].xml). Either form marks the
// package as MS-XLSB.
inline constexpr std::string_view kCtWorkbookXlsb = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
inline constexpr std::string_view kCtWorkbookXlsbAlt = "application/vnd.ms-excel.sheet.macroEnabled.main";

inline bool is_xlsb_workbook_content_type(std::string_view content_type) {
  return content_type == kCtWorkbookXlsb || content_type == kCtWorkbookXlsbAlt;
}

// Rich-value parts: XML in both package formats, at fixed paths.
inline constexpr std::string_view kRdRichValuePartPath = "xl/richData/rdrichvalue.xml";
inline constexpr std::string_view kRdRichValueStructurePartPath = "xl/richData/rdrichvaluestructure.xml";
inline constexpr std::string_view kRdRichValueTypesPartPath = "xl/richData/rdRichValueTypes.xml";
inline constexpr std::string_view kRichDataDirPrefix = "xl/richData/";
inline constexpr std::string_view kCtRdRichValue = "application/vnd.ms-excel.rdrichvalue+xml";
inline constexpr std::string_view kCtRdRichValueStructure = "application/vnd.ms-excel.rdrichvaluestructure+xml";
inline constexpr std::string_view kCtRdRichValueTypes = "application/vnd.ms-excel.rdrichvaluetypes+xml";

// Worksheet drawing part content type; an XML part in both package formats.
inline constexpr std::string_view kCtDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";

// Legacy-comment and threaded-comment part content types; XML parts in both
// package formats.
inline constexpr std::string_view kCtVmlDrawing = "application/vnd.openxmlformats-officedocument.vmlDrawing";
inline constexpr std::string_view kCtThreadedComments = "application/vnd.ms-excel.threadedcomments+xml";
inline constexpr std::string_view kCtPerson = "application/vnd.ms-excel.person+xml";

// Chart part content type.
inline constexpr std::string_view kCtChart = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

// `.xlsx` pivot part content types; an `.xlsb` package carries the binary forms instead.
inline constexpr std::string_view kCtPivotCacheDefinition =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
inline constexpr std::string_view kCtPivotCacheRecords =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
inline constexpr std::string_view kCtRichPivotRecords =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.richPivotRecords+xml";
inline constexpr std::string_view kCtPivotTable =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";

/// True for the content type of an `.xlsx` pivot table, cache definition or cache records part.
inline bool is_xml_pivot_content_type(std::string_view content_type) noexcept {
  return content_type == kCtPivotTable || content_type == kCtPivotCacheDefinition ||
         content_type == kCtPivotCacheRecords || content_type == kCtRichPivotRecords;
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_DEFS_H_
