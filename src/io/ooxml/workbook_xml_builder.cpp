//
// Workbook-level OOXML part builders: `[Content_Types].xml`,
// `_rels/.rels`, `xl/workbook.xml`, and `xl/_rels/workbook.xml.rels`.
// See header for the caller contract.
//
// The writer-only content-type and relationship-type URI constants live
// at file scope (anonymous namespace) below: keeping them with internal
// linkage avoids ODR-emit overhead in WASM for sibling TUs that do not
// consume the strings.

#include "io/ooxml/workbook_xml_builder.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "default_content_type.h"
#include "defined_name.h"
#include "defined_name_table.h"
#include "io/abs_path.h"
#include "io/dynamic_array_formula.h"
#include "io/future_functions.h"
#include "io/ooxml/emission_plan.h"
#include "io/ooxml/external_link_writer.h"
#include "io/ooxml/relationship_writer.h"
#include "io/ooxml/workbook_part_reader.h"
#include "io/ooxml_defs.h"
#include "io/protection_xml.h"
#include "io/sheet_ids.h"
#include "io/workbook_kind_ooxml.h"
#include "io/xlsb/part_paths.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "unknown_relationship.h"
#include "utils/arena.h"
#include "utils/structured_log.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

// The qualified name of the tag opening at `open` (just past '<'), and the offset where its name ends.
std::string_view TagName(std::string_view xml, std::size_t open, std::size_t* name_end) {
  std::size_t end = open;
  while (end < xml.size() && !is_xml_space(xml[end]) && xml[end] != '>' && xml[end] != '/') {
    ++end;
  }
  *name_end = end;
  return xml.substr(open, end - open);
}

std::string_view LocalPart(std::string_view qname) {
  const std::size_t colon = qname.find(':');
  return colon == std::string_view::npos ? qname : qname.substr(colon + 1U);
}

// Quote-aware: pugixml prints a literal `>` inside attribute values.
bool FindTagEnd(std::string_view xml, std::size_t open, std::size_t* end) {
  char quote = '\0';
  for (std::size_t i = open + 1U; i < xml.size(); ++i) {
    const char c = xml[i];
    if (quote != '\0') {
      if (c == quote) {
        quote = '\0';
      }
    } else if (c == '\'' || c == '"') {
      quote = c;
    } else if (c == '>') {
      *end = i;
      return true;
    }
  }
  return false;
}

// Finds the end of an element in pugixml raw-print output: elements, text and
// CDATA only, and a self-closing tag ends in `/>` with no space before it.
bool FindElementBounds(std::string_view xml, std::size_t open, std::size_t* close_open, std::size_t* end,
                       bool* self_closing) {
  std::size_t tag_end = 0;
  if (open >= xml.size() || xml[open] != '<' || !FindTagEnd(xml, open, &tag_end)) {
    return false;
  }
  if (xml[tag_end - 1U] == '/') {
    *close_open = tag_end - 1U;
    *end = tag_end + 1U;
    *self_closing = true;
    return true;
  }

  *self_closing = false;
  std::size_t depth = 1U;
  std::size_t pos = tag_end + 1U;
  while ((pos = xml.find('<', pos)) != std::string_view::npos) {
    if (xml.substr(pos, 9U) == "<![CDATA[") {
      const std::size_t cdata_end = xml.find("]]>", pos + 9U);
      if (cdata_end == std::string_view::npos) {
        return false;
      }
      pos = cdata_end + 3U;
      continue;
    }
    std::size_t child_tag_end = 0;
    if (!FindTagEnd(xml, pos, &child_tag_end)) {
      return false;
    }
    if (xml[pos + 1U] == '/') {
      if (--depth == 0U) {
        *close_open = pos;
        *end = child_tag_end + 1U;
        return true;
      }
    } else if (xml[child_tag_end - 1U] != '/') {
      ++depth;
    }
    pos = child_tag_end + 1U;
  }
  return false;
}

// `ext_lst` is pugixml raw-print output (or empty), so every matching ext has
// a real offset and well-formed bounds.
void RemoveExtsByUri(std::string& ext_lst, std::string_view uri) {
  if (ext_lst.empty()) {
    return;
  }
  pugi::xml_document document;
  const pugi::xml_parse_result parsed =
      document.load_buffer(ext_lst.data(), ext_lst.size(), pugi::parse_default, pugi::encoding_utf8);
  if (parsed.status == pugi::status_out_of_memory) {
    return;  // The save asks `check_xml_memory` and fails.
  }
  const pugi::xml_node root = document.document_element();
  assert(parsed && root && local_name(root) == "extLst");
  std::vector<std::pair<std::size_t, std::size_t>> ranges;
  for (const pugi::xml_node child : root.children()) {
    if (child.type() != pugi::node_element || local_name(child) != "ext") {
      continue;
    }
    std::size_t uri_count = 0U;
    bool matches = false;
    for (const pugi::xml_attribute attr : child.attributes()) {
      if (std::string_view(attr.name()) == "uri") {
        ++uri_count;
        matches = std::string_view(attr.value()) == uri;
      }
    }
    if (uri_count != 1U || !matches) {
      continue;
    }
    const std::ptrdiff_t offset = child.offset_debug();
    assert(offset > 0);
    const std::size_t open = static_cast<std::size_t>(offset - 1);
    std::size_t close_open = 0;
    std::size_t end = 0;
    bool self_closing = false;
    [[maybe_unused]] const bool bounded = FindElementBounds(ext_lst, open, &close_open, &end, &self_closing);
    assert(bounded);
    ranges.emplace_back(open, end);
  }
  for (auto it = ranges.rbegin(); it != ranges.rend(); ++it) {
    ext_lst.erase(it->first, it->second - it->first);
  }
}

std::string WorkbookExtPrefix(std::string_view ext_lst) {
  const std::size_t root_open = ext_lst.find('<');
  if (root_open == std::string_view::npos) {
    return {};
  }
  std::size_t name_end = 0;
  const std::string_view root = TagName(ext_lst, root_open + 1U, &name_end);
  return std::string(qname_prefix_colon(root));
}

void AppendExt(std::string& ext_lst, std::string_view ext) {
  if (ext_lst.empty()) {
    ext_lst = "<extLst>" + std::string(ext) + "</extLst>";
    return;
  }
  const std::size_t root_open = ext_lst.find('<');
  if (root_open == std::string::npos) {
    return;
  }
  std::size_t name_end = 0;
  const std::string_view root = TagName(ext_lst, root_open + 1U, &name_end);
  if (LocalPart(root) != "extLst") {
    return;
  }
  std::size_t close_open = 0;
  std::size_t end = 0;
  bool self_closing = false;
  if (!FindElementBounds(ext_lst, root_open, &close_open, &end, &self_closing)) {
    return;
  }
  if (self_closing) {
    const std::string close = "</" + std::string(root) + ">";
    ext_lst.replace(close_open, end - close_open, ">" + std::string(ext) + close);
  } else {
    ext_lst.insert(close_open, ext.data(), ext.size());
  }
}

// The opening tag of an `ext` element in `prefix`'s namespace, declaring `ns_prefix` for its content.
std::string ExtOpen(std::string_view prefix, std::string_view uri, std::string_view ns_prefix, std::string_view ns) {
  return "<" + std::string(prefix) + "ext uri=\"" + std::string(uri) + "\" xmlns:" + std::string(ns_prefix) + "=\"" +
         std::string(ns) + "\">";
}

std::string ExtClose(std::string_view prefix) {
  return "</" + std::string(prefix) + "ext>";
}

std::string BuildCalcFeaturesExt(const Workbook& wb, std::string_view prefix) {
  std::string ext = ExtOpen(prefix, kCalcFeaturesExtUri, "xcalcf", kNsCalcFeatures) + "<xcalcf:calcFeatures>";
  for (const std::string& name : wb.calc_features()) {
    ext.append("<xcalcf:feature");
    append_xml_attr(ext, "name", name);
    ext.append("/>");
  }
  ext.append("</xcalcf:calcFeatures>" + ExtClose(prefix));
  return ext;
}

// `ext_lst` (a raw <extLst>, possibly empty) with generated workbook
// extensions appended after retained extensions and before the stamp.
std::string WithGeneratedWorkbookExts(std::string ext_lst, const Workbook& wb) {
  RemoveExtsByUri(ext_lst, kCompatibilityVersionExtUri);
  const std::vector<std::string>& calc_features = wb.calc_features();
  const std::string prefix = WorkbookExtPrefix(ext_lst);
  if (!calc_features.empty()) {
    RemoveExtsByUri(ext_lst, kCalcFeaturesExtUri);
    AppendExt(ext_lst, BuildCalcFeaturesExt(wb, prefix));
  }
  const std::optional<std::uint32_t> version = wb.compatibility_stamp();
  if (!version.has_value()) {
    return ext_lst;
  }
  std::string ext =
      ExtOpen(prefix, kCompatibilityVersionExtUri, "xlwcv", kNsWorkbookCompatibilityVersion) + "<xlwcv:version";
  if (const std::optional<std::uint32_t> warn = wb.compatibility_warn_below(); warn.has_value()) {
    ext += " warnBelowVersion=\"" + std::to_string(*warn) + "\"";
  }
  ext += " setVersion=\"" + std::to_string(*version) + "\"/>" + ExtClose(prefix);
  AppendExt(ext_lst, ext);
  return ext_lst;
}

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------
// `kXmlDecl` lives in `io/xml_utils.h` and is shared with comments / cf
// writers (single source of truth for the XML 1.0 prologue).
//
// Relationship type URIs live in `io/ooxml_defs.h`.

constexpr std::string_view kCtWorksheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
constexpr std::string_view kCtChartsheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";
constexpr std::string_view kCtStyles = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
constexpr std::string_view kCtSharedStrings =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
constexpr std::string_view kCtSheetMetadata =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
constexpr std::string_view kCtTable = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
constexpr std::string_view kCtComments = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
constexpr std::string_view kCtExternalLink =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

/// The `x15ac:absPath` Excel writes after `<workbookPr>`, inside its
/// `mc:AlternateContent`, naming the location's folder (`abs_path_text`);
/// empty when the location has no folder. `x15` is declared here unless the
/// root already declares it, so the `Requires` prefix always resolves.
std::string BuildAbsPath(const Workbook& wb) {
  const std::string url = abs_path_text(wb);
  if (url.empty()) {
    return {};
  }
  std::string out = "<mc:AlternateContent";
  append_xml_ns_decl(out, "mc", kNsMarkupCompat);
  if (wb.workbook_root_extra_attrs().find("xmlns:x15=\"") == std::string::npos) {
    append_xml_ns_decl(out, "x15", kNsX15);
  }
  out.append("><mc:Choice Requires=\"x15\"><x15ac:absPath");
  append_xml_attr(out, "url", url);
  append_xml_ns_decl(out, "x15ac", kNsX15ac);
  out.append("/></mc:Choice></mc:AlternateContent>");
  return out;
}

/// Synchronises the date-system attributes in a retained `<workbookPr>`
/// fragment with the model flag. For a parseable fragment, the reader's
/// canonical `date1904` and legacy `1904` attributes are removed before the
/// writer emits the canonical name when the model is true. A semantically
/// matching canonical fragment is returned byte-for-byte so unrelated raw
/// attributes do not drift on a no-op save. A malformed fragment stays opaque
/// to preserve the established passthrough contract.
std::string SynchronizedWorkbookPr(const Workbook& wb) {
  const std::string& raw = wb.workbook_pr_xml();
  if (raw.empty()) {
    return wb.date1904() ? std::string("<workbookPr date1904=\"1\"/>") : std::string();
  }

  pugi::xml_document doc;
  const pugi::xml_parse_result parsed =
      doc.load_buffer(raw.data(), raw.size(), pugi::parse_default, pugi::encoding_utf8);
  pugi::xml_node root = doc.first_child();
  if (!parsed || !root || root.type() != pugi::node_element || std::string_view(root.name()) != "workbookPr") {
    // Keep the established raw-fragment contract when an extension or a
    // non-conforming producer supplied a fragment pugixml cannot parse.
    return raw;
  }

  const char* const legacy_name = "1904";
  const pugi::xml_attribute legacy = root.attribute(legacy_name);
  const bool raw_date1904 = read_xsd_bool(root, "date1904", false) || read_xsd_bool(root, legacy_name, false);
  if (!legacy && raw_date1904 == wb.date1904()) {
    return raw;
  }

  root.remove_attribute("date1904");
  root.remove_attribute(legacy_name);
  if (wb.date1904()) {
    pugi::xml_attribute date_attr = root.append_attribute("date1904");
    date_attr.set_value("1");
  }
  return raw_xml(root);
}

void AppendDefinedNamesBlock(std::string& out, const DefinedNameTable& table, ExcelHost host,
                             const parser::ExternalBookIndexer& indexer, WriteDiagnostics* diagnostics) {
  const std::vector<DefinedName>& names = table.entries();
  bool opened = false;
  for (const DefinedName& n : names) {
    // An .xlsx without a macro sheet cannot hold a macro name: Excel refuses one on open and leaves one out on save.
    if (n.macro_kind != NameMacroKind::kNone) {
      StructuredLog("ooxml_writer.macro_name_left_out").field("name", std::string_view(n.name)).warn();
      if (diagnostics != nullptr) {
        ++diagnostics->deferred_feature_count;
      }
      continue;
    }
    if (!opened) {
      out.append("  <definedNames>\n");
      opened = true;
    }
    out.append("    <definedName");
    append_xml_attr_text(out, "name", n.name);
    if (n.local_sheet_id >= 0) {
      append_xml_attr_int(out, "localSheetId", n.local_sheet_id);
    }
    if (n.hidden) {
      emit_xsd_bool_attr(out, "hidden", true);
    }
    if (!n.comment.empty()) {
      append_xml_attr_text(out, "comment", n.comment);
    }
    out.append(n.extra_attrs);
    // Re-apply Excel's hidden storage prefixes (`_xlfn.` / `_xlfn._xlws.`
    // on the enumerated future functions, `_xlpm.` on LET / LAMBDA
    // parameters), mirroring the cell <f> writer: `n.formula` was
    // normalised to the canonical formula-bar form on ingestion
    // (parser::strip_storage_prefixes in defined_names.cpp), and a real
    // Excel reading this file needs the prefixed spelling back to resolve
    // modern functions instead of showing #NAME?. On any parse failure,
    // fall back to the canonical text unchanged.
    Arena formula_arena;
    parser::Parser formula_parser(n.formula, formula_arena, parser::name_body_options());
    parser::AstNode* formula_root = formula_parser.parse();
    std::string text = n.formula;
    if (formula_root != nullptr && formula_parser.errors().empty()) {
      // A name resolves among `n`'s own scope's names, then the workbook-scope ones.
      const xlsb::NameShapes defined = [&table, &n](const parser::AstNode& node) {
        xlsb::NameShape shape;
        shape.defined =
            node.kind() == parser::NodeKind::NameRef &&
            table.index().resolve_local_then_book(node.as_name(), n.local_sheet_id) != DefinedNameIndex::kNotFound;
        return shape;
      };
      const std::vector<const parser::AstNode*> function_values = xlsb::function_value_refs(*formula_root, defined);
      const HiddenBuiltinScope hidden_scope{&table, n.local_sheet_id};
      const parser::ExternalBookIndexer name_indexer = WithBareHiddenBuiltins(indexer, hidden_scope);
      const std::string storage =
          parser::format_formula_storage(*formula_root, storage_call_speller(host), {&call_binds_builtin, host},
                                         /*omitted_at=*/nullptr, &name_indexer, &function_values);
      // Only re-spell when the storage form differs in substance, keeping
      // the text's own whitespace; a classic formula is emitted verbatim
      // below to preserve its exact spelling.
      if (NeedsStorageSpelling(*formula_root, storage)) {
        text = parser::respell_storage_over_source(n.formula, storage);
      }
    }
    out.append(xml_space_attr(text)).append(">");
    AppendXmlEscaped(out, text);
    out.append("</definedName>\n");
  }
  if (opened) {
    out.append("  </definedNames>\n");
  }
}

}  // namespace

std::string BuildContentTypes(const Workbook& wb, const EmissionPlan& plan) {
  std::string out;
  out.reserve(512 + wb.sheet_count() * 128 + plan.passthrough_kept.size() * 128);
  out.append(kXmlDecl);
  out.append("<Types");
  append_xml_ns_decl(out, "", kNsContentTypes);
  out.append(">\n");
  // Track which extensions we have already declared so the captured
  // source `<Default>` entries below do not duplicate the fixed ones.
  std::unordered_set<std::string> emitted_default_extensions;
  AppendDefault(out, "rels", kCtPackageRels);
  emitted_default_extensions.insert("rels");
  AppendDefault(out, "xml", kCtXml);
  emitted_default_extensions.insert("xml");
  // VML drawings are referenced by extension via a Default; this lets
  // the per-sheet VML stub avoid an Override entry. Emitted only when
  // at least one sheet has comments (i.e. a VML companion is needed).
  bool any_comments = false;
  for (const EmissionPlan::CommentsPlan& cplan : plan.comments_by_sheet) {
    if (cplan.numeric_id != 0) {
      any_comments = true;
      break;
    }
  }
  if (any_comments) {
    AppendDefault(out, "vml", kCtVmlDrawing);
    emitted_default_extensions.insert("vml");
  }
  // Round-trip the source `<Default>` registrations. Binary and media
  // parts (vbaProject.bin, xl/media/* images, VML companions, printer
  // settings, ...) are declared here by extension rather than through a
  // per-part `<Override>`. Without re-emitting them, the Default-typed
  // passthrough parts we preserve would have no resolvable content type
  // and Excel would open the package in "needs repair" mode.
  // A registration naming an MS-XLSB binary part type is the exception:
  // it travels on a workbook read from `.xlsb`, where the extension it
  // claims (`bin`) belongs to that container's record streams, none of
  // which are emitted here.
  for (const DefaultContentType& def : wb.default_content_types()) {
    if (def.extension.empty() || def.content_type.empty()) {
      continue;
    }
    if (IsXlsbBinaryContentType(def.content_type)) {
      continue;
    }
    if (!emitted_default_extensions.insert(def.extension).second) {
      continue;
    }
    AppendDefault(out, def.extension, def.content_type);
  }
  AppendOverride(out, kWorkbookPartPath, workbook_kind_content_type(wb.kind()));
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (IsConvertedChartsheet(wb.sheet(i))) {
      AppendOverride(out, plan.sheet_paths[i], kCtChartsheet);
    } else if (!IsKeptOpaqueSheet(wb.sheet(i))) {
      AppendOverride(out, plan.sheet_paths[i], kCtWorksheet);
    }
  }
  AppendOverride(out, kStylesPartPath, kCtStyles);
  if (plan.generated_metadata) {
    AppendOverride(out, kMetadataPartPath, kCtSheetMetadata);
  }
  if (!plan.rich_errors.empty()) {
    AppendOverride(out, kRdRichValuePartPath, kCtRdRichValue);
    AppendOverride(out, kRdRichValueStructurePartPath, kCtRdRichValueStructure);
    AppendOverride(out, kRdRichValueTypesPartPath, kCtRdRichValueTypes);
  }
  if (plan.generated_shared_strings) {
    AppendOverride(out, kSharedStringsPartPath, kCtSharedStrings);
  }
  // Per-table overrides (one per emitted table part, regardless of
  // owning sheet).
  for (const auto& per_sheet : plan.tables_by_sheet) {
    for (const EmissionPlan::PerSheetTable& t : per_sheet) {
      AppendOverride(out, t.path, kCtTable);
    }
  }
  // Pivot caches: one Override per definition + one per records part.
  for (const EmissionPlan::PivotCachePlan& c : plan.pivot_caches) {
    AppendOverride(out, c.definition_path, kCtPivotCacheDefinition);
    if (!c.records_path.empty()) {
      AppendOverride(out, c.records_path, c.rich_records ? kCtRichPivotRecords : kCtPivotCacheRecords);
    }
  }
  // Pivot tables: one Override per part.
  for (const auto& per_sheet : plan.pivot_tables_by_sheet) {
    for (const EmissionPlan::PivotTablePlan& t : per_sheet) {
      AppendOverride(out, t.path, kCtPivotTable);
    }
  }
  // Comments parts: one Override per part. VML drawings are covered
  // by the `Default Extension="vml"` entry above and need no Override.
  for (const EmissionPlan::CommentsPlan& cplan : plan.comments_by_sheet) {
    if (cplan.comments_path.empty()) {
      continue;
    }
    AppendOverride(out, cplan.comments_path, kCtComments);
    if (!cplan.threaded_path.empty()) {
      AppendOverride(out, cplan.threaded_path, kCtThreadedComments);
    }
  }
  if (plan.generated_persons) {
    AppendOverride(out, kPersonsPartPath, kCtPerson);
  }
  // Generated external-link bodies; a kept loaded body is a passthrough
  // part and gets its Override below.
  for (const EmissionPlan::ExternalLinkPlan& e : plan.external_links) {
    if (!e.generated_body.empty()) {
      AppendOverride(out, e.part_path, kCtExternalLink);
    }
  }
  // Passthrough overrides: only for entries that carried an explicit
  // ContentType in the source archive. Default-typed parts (empty
  // content_type) must NOT appear as Overrides — the package's
  // `<Default Extension=...>` entries already cover them.
  AppendPassthroughOverrides(out, plan.passthrough_kept);
  out.append("</Types>\n");
  return out;
}

std::string BuildPackageRels(const Workbook& wb, const EmissionPlan& plan, WriteDiagnostics* diagnostics) {
  return BuildPackageRels(wb, kWorkbookPartPath, plan.passthrough_kept, plan.passthrough_path_index,
                          "ooxml_writer.package_rel_skipped", diagnostics);
}

std::string BuildPackageRels(const Workbook& wb, std::string_view workbook_target,
                             const std::vector<const PassthroughPart*>& passthrough_kept,
                             std::string_view skipped_event, WriteDiagnostics* diagnostics) {
  PassthroughPathIndex passthrough_path_index;
  passthrough_path_index.reset(passthrough_kept);
  return BuildPackageRels(wb, workbook_target, passthrough_kept, passthrough_path_index, skipped_event, diagnostics);
}

std::string BuildPackageRels(const Workbook& wb, std::string_view workbook_target,
                             const std::vector<const PassthroughPart*>& passthrough_kept,
                             const PassthroughPathIndex& passthrough_path_index, std::string_view skipped_event,
                             WriteDiagnostics* diagnostics) {
  std::string out;
  out.reserve(384);
  out.append(kXmlDecl);
  BeginRelationships(out);
  AppendRelationship(out, 1, kRelOfficeDocument, workbook_target);
  std::uint32_t next_rid = 2;
  // docProps parts ride the passthrough path but need package-level rels or
  // Excel treats them as orphaned (and drops the document properties).
  if (passthrough_path_index.contains(passthrough_kept, "docProps/core.xml")) {
    AppendRelationship(out, next_rid++, kRelCoreProperties, "docProps/core.xml");
  }
  if (passthrough_path_index.contains(passthrough_kept, "docProps/app.xml")) {
    AppendRelationship(out, next_rid++, kRelExtendedProperties, "docProps/app.xml");
  }
  if (passthrough_path_index.contains(passthrough_kept, "docProps/custom.xml")) {
    AppendRelationship(out, next_rid++, kRelCustomProperties, "docProps/custom.xml");
  }
  for (const UnknownRelationship& r : wb.unknown_package_rels()) {
    if (!r.target_external && !passthrough_path_index.contains(passthrough_kept, r.target)) {
      RecordDroppedRelationship(skipped_event, r.type, r.target, diagnostics);
      continue;
    }
    AppendRelationship(out, next_rid++, r.type, r.target, r.target_external);
  }
  EndRelationships(out);
  return out;
}

namespace {

// Rewrites each `r:id` under `node` to the id the writer assigns. An element
// whose relationship is not written is removed, and so is every ancestor
// the removal leaves without element children. True when anything was removed.
bool RemapRelationshipIdsUnder(pugi::xml_node node, const std::vector<std::pair<std::string, std::string>>& id_map) {
  bool removed = false;
  for (pugi::xml_node child = node.first_child(); child;) {
    const pugi::xml_node next = child.next_sibling();
    if (child.type() == pugi::node_element) {
      if (pugi::xml_attribute rid = child.attribute("r:id"); rid) {
        const std::string_view id = rid.value();
        const auto hit =
            std::find_if(id_map.begin(), id_map.end(), [&id](const auto& entry) { return entry.first == id; });
        if (hit == id_map.end()) {
          node.remove_child(child);
          removed = true;
          child = next;
          continue;
        }
        rid.set_value(hit->second.c_str());
      }
      if (RemapRelationshipIdsUnder(child, id_map)) {
        removed = true;
        if (!has_element_child(child)) {
          node.remove_child(child);
        }
      }
    }
    child = next;
  }
  return removed;
}

// `ext_lst` (a raw <extLst>, possibly empty) with the caches only slicers use listed in its pivot cache extension,
// which goes first, as Excel writes it.
std::string WithSlicerOnlyCaches(std::string ext_lst, const EmissionPlan& plan) {
  if (std::none_of(plan.pivot_caches.begin(), plan.pivot_caches.end(),
                   [](const EmissionPlan::PivotCachePlan& c) { return c.slicers_only; })) {
    return ext_lst;
  }
  pugi::xml_document doc;
  if (ext_lst.empty() || !doc.load_string(ext_lst.c_str())) {
    doc.load_string("<extLst/>");
  }
  pugi::xml_node root = doc.document_element();
  const std::string prefix(qname_prefix_colon(root.name()));
  pugi::xml_node ext;
  for (const pugi::xml_node& child : root.children()) {
    if (local_name(child) == "ext" && kPivotCachesExtUri == child.attribute("uri").value()) {
      ext = child;
    }
  }
  if (!ext) {
    ext = root.prepend_child((prefix + "ext").c_str());
    set_attr(ext, "uri", kPivotCachesExtUri);
    set_attr(ext, "xmlns:x14", kNsX14);
  }
  pugi::xml_node list = first_element_child(ext);
  if (!list) {
    list = ext.append_child("x14:pivotCaches");
  }
  for (const EmissionPlan::PivotCachePlan& c : plan.pivot_caches) {
    if (c.slicers_only) {
      pugi::xml_node cache = list.append_child((prefix + "pivotCache").c_str());
      set_attr(cache, "cacheId", c.cache_id);
      set_attr(cache, "r:id", rel_id_text(c.workbook_rid));
    }
  }
  return raw_xml(root);
}

// Rewrites each `r:id` in a raw workbook fragment from its source
// relationship id to the id the writer assigns; an element naming a
// relationship that is not written is dropped rather than left pointing at
// whatever the stale id now numbers. Empty when nothing is left.
std::string RemapRelationshipIds(const Workbook& wb, const EmissionPlan& plan, const std::string& xml) {
  if (xml.find(" r:id=\"") == std::string::npos) {
    return xml;
  }
  pugi::xml_document doc;
  if (!doc.load_string(xml.c_str()) || !doc.document_element()) {
    return {};
  }
  std::vector<std::pair<std::string, std::string>> id_map;
  BuildWorkbookRels(wb.sheet_count(), plan, wb, nullptr, &id_map);
  const pugi::xml_node root = doc.document_element();
  if (RemapRelationshipIdsUnder(root, id_map) && !has_element_child(root)) {
    return {};
  }
  return raw_xml(root);
}

}  // namespace

std::string BuildWorkbookXml(const Workbook& wb, const EmissionPlan& plan, WriteDiagnostics* diagnostics) {
  std::string out;
  out.reserve(512 + wb.sheet_count() * 96 + wb.defined_names().size() * 96 + plan.pivot_caches.size() * 64);
  out.append(kXmlDecl);
  out.append("<workbook");
  append_xml_ns_decl(out, "", kNsSpreadsheetMl);
  append_xml_ns_decl(out, "r", kNsOfficeRelationships);
  // Re-declare the source root's extra namespaces (xr2 / x15 / mc:Ignorable
  // etc.) so namespaced attributes carried inside the raw <bookViews> /
  // <workbookPr> captures below resolve to a declared prefix. Without this
  // the fragment is malformed XML and Excel refuses the file.
  out.append(wb.workbook_root_extra_attrs());
  out.append(">\n");
  // Retained children go back ahead of the first emitted element whose slot
  // follows theirs; the list is sorted by slot, so one cursor suffices.
  const WorksheetRawExtensions& raw_children = wb.raw_children();
  std::size_t raw_cursor = 0;
  const auto emit_line = [&](std::string_view xml) {
    out.append("  ");
    out.append(xml);
    out.push_back('\n');
  };
  const auto flush_raw_before = [&](std::string_view element) {
    const std::size_t slot = ooxml::workbook_child::slot_of(element);
    while (raw_cursor < raw_children.size() && raw_children[raw_cursor].slot < slot) {
      emit_line(raw_children[raw_cursor++].xml);
    }
  };
  // Workbook-level elements that precede <sheets> in ECMA-376 order
  // (fileVersion, fileSharing, workbookPr, workbookProtection, bookViews,
  // sheets, ...). Each is re-emitted verbatim from its raw capture so the
  // date system, protection, and tab-selection state survive the round
  // trip. When no raw <workbookPr> was captured but the 1904 date-system
  // flag was set programmatically, synthesise a minimal element so the
  // attribute is not lost.
  if (!wb.file_version_xml().empty()) {
    emit_line(wb.file_version_xml());
  }
  flush_raw_before("fileSharing");
  if (!wb.file_sharing_xml().empty()) {
    if (const std::string sharing = saved_protection_xml(wb.file_sharing_xml()); !sharing.empty()) {
      emit_line(sharing);
    }
  }
  flush_raw_before("workbookPr");
  const std::string workbook_pr_xml = SynchronizedWorkbookPr(wb);
  if (!workbook_pr_xml.empty()) {
    emit_line(workbook_pr_xml);
  }
  // Regenerated from the location; the reader drops the captured one.
  if (const std::string abs_path = BuildAbsPath(wb); !abs_path.empty()) {
    emit_line(abs_path);
  }
  flush_raw_before("workbookProtection");
  if (!wb.workbook_protection_xml().empty()) {
    emit_line(saved_protection_xml(wb.workbook_protection_xml()));
  }
  flush_raw_before("bookViews");
  if (const std::string book_views = wb.book_views_for_save(); !book_views.empty()) {
    emit_line(book_views);
  }
  flush_raw_before("sheets");
  out.append("  <sheets>\n");
  const std::vector<std::uint32_t> sheet_ids = assign_sheet_ids(wb);
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    out.append("    <sheet");
    append_xml_attr_text(out, "name", wb.sheet(i).name());
    append_xml_attr_uint(out, "sheetId", sheet_ids[i]);
    const std::string rid = rel_id_text(SheetRelId(i));
    append_xml_attr(out, "r:id", rid);
    // Excel records tab visibility on the workbook part via the
    // `state` attribute. We OR-merge that with `<sheetPr><tabHidden/>`
    // on the worksheet part inside `BuildWorksheetXml`, so either
    // path round-trips correctly. Keeping the workbook-side emission
    // here mirrors what Excel writes by default. `visible` is the
    // schema default and Excel omits it, so only the two hidden states
    // produce an attribute.
    switch (wb.sheet(i).view().visibility()) {
      case SheetVisibility::kVisible:
        break;
      case SheetVisibility::kHidden:
        append_xml_attr(out, "state", "hidden");
        break;
      case SheetVisibility::kVeryHidden:
        append_xml_attr(out, "state", "veryHidden");
        break;
    }
    out.append("/>\n");
  }
  out.append("  </sheets>\n");
  flush_raw_before("externalReferences");
  // <externalReferences> precedes <definedNames> per ECMA-376 element
  // order (sheets, functionGroups, externalReferences, definedNames,
  // ...). Emit only when the workbook actually carries cross-workbook
  // references so freshly-created files stay diff-friendly.
  {
    std::string external_refs;
    for (const EmissionPlan::ExternalLinkPlan& e : plan.external_links) {
      if (!e.written) {
        continue;
      }
      external_refs.append("    <externalReference");
      const std::string rid = rel_id_text(e.workbook_rid);
      append_xml_attr(external_refs, "r:id", rid);
      external_refs.append("/>\n");
    }
    if (!external_refs.empty()) {
      out.append("  <externalReferences>\n");
      out.append(external_refs);
      out.append("  </externalReferences>\n");
    }
  }
  flush_raw_before("definedNames");
  // <definedNames> sits between <sheets> and <calcPr>/end-of-workbook
  // per OOXML schema (cf. ECMA-376 sheet ordering).
  const parser::ExternalBookIndexer indexer = plan.external_link_ordinals.indexer();
  AppendDefinedNamesBlock(out, wb.defined_name_table(), wb.excel_profile().host, indexer, diagnostics);
  flush_raw_before("calcPr");
  // <calcPr> persists Excel's workbook-level calculation policy
  // (`calcMode` + iterative trio). Emit only when at least one
  // attribute differs from the spec defaults; a new workbook carries calcId,
  // so it writes `<calcPr calcId="191029"/>`. Element order per ECMA-376:
  // sheets, functionGroups, externalReferences, definedNames, calcPr,
  // oleSize, customWorkbookViews, pivotCaches, ...
  {
    const Workbook::CalcMode calc_mode = wb.calc_mode();
    const IterativeOptions& iter = wb.iterative_options();
    const CalcOptions& calc = wb.calc_options();
    if (!calc_settings_are_default(calc_mode, iter, calc)) {
      out.append("  <calcPr");
      if (calc.has_calc_id) {
        append_xml_attr_uint(out, "calcId", calc.calc_id);
      }
      if (calc_mode == Workbook::CalcMode::kManual) {
        append_xml_attr(out, "calcMode", "manual");
      } else if (calc_mode == Workbook::CalcMode::kAutoNoTable) {
        append_xml_attr(out, "calcMode", "autoNoTable");
      }
      if (calc.full_calc_on_load) {
        emit_xsd_bool_attr(out, "fullCalcOnLoad", true);
      }
      if (calc.ref_mode == RefMode::kR1C1) {
        append_xml_attr(out, "refMode", "R1C1");
      }
      if (iter.enabled) {
        emit_xsd_bool_attr(out, "iterate", true);
      }
      if (iter.max_iterations != kDefaultMaxIterations) {
        append_xml_attr_uint(out, "iterateCount", iter.max_iterations);
      }
      if (iter.max_change != kDefaultMaxChange) {
        append_xml_attr_number(out, "iterateDelta", iter.max_change);
      }
      if (!calc.full_precision) {
        emit_xsd_bool_attr(out, "fullPrecision", false);
      }
      // Excel saves a book with a stale formula as not fully calculated.
      if (!calc.calc_completed || plan.stale_formulas) {
        emit_xsd_bool_attr(out, "calcCompleted", false);
      }
      if (!calc.calc_on_save) {
        emit_xsd_bool_attr(out, "calcOnSave", false);
      }
      if (!calc.concurrent_calc) {
        emit_xsd_bool_attr(out, "concurrentCalc", false);
      }
      if (calc.has_concurrent_manual_count) {
        append_xml_attr_uint(out, "concurrentManualCount", calc.concurrent_manual_count);
      }
      if (calc.force_full_calc) {
        emit_xsd_bool_attr(out, "forceFullCalc", true);
      }
      out.append("/>\n");
    }
  }
  flush_raw_before("customWorkbookViews");
  if (!plan.custom_views.book_xml.empty()) {
    emit_line(plan.custom_views.book_xml);
  }
  flush_raw_before("pivotCaches");
  // A cache the reader left unmodelled is listed under the id its retained relationship is written with; one whose
  // relationship is not written, or whose id a modelled cache now holds, is not.
  std::vector<std::pair<std::uint32_t, std::string>> unmodelled_caches;
  if (!wb.unmodelled_pivot_caches().empty()) {
    std::vector<std::pair<std::string, std::string>> id_map;
    BuildWorkbookRels(wb.sheet_count(), plan, wb, nullptr, &id_map);
    for (const Workbook::UnmodelledPivotCache& cache : wb.unmodelled_pivot_caches()) {
      const auto written = std::find_if(id_map.begin(), id_map.end(),
                                        [&cache](const auto& entry) { return entry.first == cache.rel_id; });
      const bool id_taken =
          std::any_of(plan.pivot_caches.begin(), plan.pivot_caches.end(),
                      [&cache](const EmissionPlan::PivotCachePlan& c) { return c.cache_id == cache.cache_id; });
      if (written != id_map.end() && !id_taken) {
        unmodelled_caches.emplace_back(cache.cache_id, written->second);
      }
    }
  }
  // <pivotCaches> follows <calcPr> in the ECMA-376 schema element order.
  const bool lists_modelled = std::any_of(plan.pivot_caches.begin(), plan.pivot_caches.end(),
                                          [](const EmissionPlan::PivotCachePlan& c) { return !c.slicers_only; });
  if (lists_modelled || !unmodelled_caches.empty()) {
    out.append("  <pivotCaches>\n");
    const auto append_pivot_cache = [&out](std::uint32_t cache_id, std::string_view rid) {
      out.append("    <pivotCache");
      append_xml_attr_uint(out, "cacheId", cache_id);
      append_xml_attr(out, "r:id", rid);
      out.append("/>\n");
    };
    for (const EmissionPlan::PivotCachePlan& c : plan.pivot_caches) {
      if (!c.slicers_only) {
        append_pivot_cache(c.cache_id, rel_id_text(c.workbook_rid));
      }
    }
    for (const auto& [cache_id, rid] : unmodelled_caches) {
      append_pivot_cache(cache_id, rid);
    }
    out.append("  </pivotCaches>\n");
  }
  flush_raw_before("extLst");
  if (const std::string ext_lst = WithGeneratedWorkbookExts(
          WithSlicerOnlyCaches(RemapRelationshipIds(wb, plan, wb.workbook_ext_lst_xml()), plan), wb);
      !ext_lst.empty()) {
    emit_line(ext_lst);
  }
  flush_raw_before({});
  out.append("</workbook>\n");
  return out;
}

std::string BuildWorkbookRels(std::size_t sheet_count, const EmissionPlan& plan, const Workbook& wb,
                              WriteDiagnostics* diagnostics, std::vector<std::pair<std::string, std::string>>* id_map) {
  std::string out;
  out.reserve(256 + sheet_count * 192 + plan.pivot_caches.size() * 192 + wb.unknown_workbook_rels().size() * 192);
  out.append(kXmlDecl);
  BeginRelationships(out);
  for (std::size_t i = 0; i < sheet_count; ++i) {
    const Sheet& sheet = wb.sheet(i);
    AppendRelationship(out, SheetRelId(i),
                       IsKeptOpaqueSheet(sheet) ? sheet.opaque_ooxml_relationship_type() : kRelWorksheet,
                       TargetRelativeToWorkbook(plan.sheet_paths[i]));
  }
  // Styles relationship follows the worksheet relationships.
  AppendRelationship(out, StylesRelId(sheet_count), kRelStyles, "styles.xml");
  if (plan.generated_shared_strings) {
    AppendRelationship(out, SharedStringsRelId(sheet_count), kRelSharedStrings, "sharedStrings.xml");
  }
  // Pivot-cache definition relationships, one per planned cache. Targets
  // are relative to the workbook directory (`xl/`); we strip the `xl/`
  // prefix from `definition_path` so the form matches what Excel emits
  // (e.g. `Target="pivotCache/pivotCacheDefinition1.xml"`).
  for (const EmissionPlan::PivotCachePlan& c : plan.pivot_caches) {
    AppendRelationship(out, c.workbook_rid, kRelPivotCacheDefinition, TargetRelativeToWorkbook(c.definition_path));
  }
  // External link relationships. Same `xl/` prefix stripping as pivot
  // caches above; targets land as `Target="externalLinks/externalLink1.xml"`.
  // Subject to the same "target must actually be written" rule the unknown
  // relationships below follow: an OLE / DDE link whose body never arrived
  // would otherwise leave a dangling edge and Excel would open the result
  // in repair mode.
  for (const EmissionPlan::ExternalLinkPlan& e : plan.external_links) {
    if (!e.written) {
      RecordDroppedRelationship("ooxml_writer.workbook_rel_skipped", kRelExternalLink, e.part_path, diagnostics);
      continue;
    }
    AppendRelationship(out, e.workbook_rid, kRelExternalLink, TargetRelativeToWorkbook(e.part_path),
                       /*target_external=*/false);
  }
  // Round-tripped relationships whose Type URI the reader did not
  // recognise (theme, vbaProject, customXml, ...). Without
  // these the passthrough parts they point at become orphans and Excel
  // opens the package in "needs repair" mode. Fresh deterministic rIds
  // sit past the worksheet / styles / pivot / external-link numbering.
  std::uint32_t next_rid = FirstOptionalRelId(sheet_count, plan.generated_shared_strings) +
                           static_cast<std::uint32_t>(plan.pivot_caches.size() + plan.external_links.size());
  auto has_unknown_rel = [&wb](std::string_view type, std::string_view resolved_target) {
    for (const UnknownRelationship& r : wb.unknown_workbook_rels()) {
      if (!r.target_external && r.type == type && r.target == resolved_target) {
        return true;
      }
    }
    return false;
  };
  if (HasPassthroughPart(plan, "xl/theme/theme1.xml") && !has_unknown_rel(kRelTheme, "xl/theme/theme1.xml")) {
    AppendRelationship(out, next_rid++, kRelTheme, "theme/theme1.xml");
  }
  if (!plan.generated_shared_strings && HasPassthroughPart(plan, kSharedStringsPartPath)) {
    AppendRelationship(out, next_rid++, kRelSharedStrings, "sharedStrings.xml");
  }
  if (plan.generated_metadata) {
    AppendRelationship(out, next_rid++, kRelSheetMetadata, "metadata.xml");
  }
  if (!plan.rich_errors.empty()) {
    AppendRelationship(out, next_rid++, kRelRdRichValue, TargetRelativeToWorkbook(kRdRichValuePartPath));
    AppendRelationship(out, next_rid++, kRelRdRichValueStructure,
                       TargetRelativeToWorkbook(kRdRichValueStructurePartPath));
    AppendRelationship(out, next_rid++, kRelRdRichValueTypes, TargetRelativeToWorkbook(kRdRichValueTypesPartPath));
  }
  if (plan.generated_persons) {
    AppendRelationship(out, next_rid++, kRelPerson, TargetRelativeToWorkbook(kPersonsPartPath));
  }
  for (const UnknownRelationship& r : wb.unknown_workbook_rels()) {
    // A converted `xl/metadata.bin` is related as the generated `metadata.xml` above.
    if (plan.converted_metadata.has_value() && !r.target_external && r.type == kRelSheetMetadata &&
        r.target == xlsb::kMetadataBinPath) {
      continue;
    }
    // Only emit a relationship whose target actually exists in the
    // output package. External targets need no local part. Internal
    // targets must resolve to a passthrough part we are re-emitting;
    // otherwise the relationship would dangle and Excel would open the
    // package in "needs repair" mode. A part that was dropped upstream
    // (e.g. collided with a generated path, or was never captured)
    // surfaces here as a skipped relationship with a warning rather
    // than a silent dangling reference.
    if (!r.target_external && !HasPassthroughPart(plan, r.target)) {
      RecordDroppedRelationship("ooxml_writer.workbook_rel_skipped", r.type, r.target, diagnostics);
      continue;
    }
    const std::string target = r.target_external ? r.target : TargetRelativeToWorkbook(r.target);
    if (id_map != nullptr) {
      id_map->emplace_back(r.id, rel_id_text(next_rid));
    }
    AppendRelationship(out, next_rid++, std::string_view(r.type), target, r.target_external);
  }
  EndRelationships(out);
  return out;
}

}  // namespace io
}  // namespace formulon
