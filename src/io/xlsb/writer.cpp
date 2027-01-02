//
// Implementation of the MS-XLSB package writer. See `io/xlsb/writer.h`
// for the contract. The implementation mirrors the structure of
// `io/ooxml_writer.cpp`: build an emission plan (`io/xlsb/emission_plan.h`:
// which sheet owns which numeric id, which passthrough parts survive
// collision detection), then compose the parts and pipe them through miniz.

#include "io/xlsb/writer.h"

#include <algorithm>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "cell_style_save_plan.h"
#include "chart/chart_cache.h"
#include "chart/chart_ref.h"
#include "column_width.h"
#include "external_link.h"
#include "io/comments_writer.h"
#include "io/dxf_save_plan.h"
#include "io/dynamic_array_formula.h"
#include "io/num_fmt_save_plan.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/relationship_writer.h"
#include "io/ooxml/workbook_part_reader.h"
#include "io/ooxml/workbook_xml_builder.h"
#include "io/ooxml/zip_part_writer.h"
#include "io/ooxml_defs.h"
#include "io/passthrough_part_index.h"
#include "io/protection_xml.h"
#include "io/rich_value_errors.h"
#include "io/rich_values.h"
#include "io/sheet_selection.h"
#include "io/threaded_comments_io.h"
#include "io/writer_common.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/cell_watch_records.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/chartsheet_records.h"
#include "io/xlsb/comments_records.h"
#include "io/xlsb/custom_property_records.h"
#include "io/xlsb/data_consolidate_records.h"
#include "io/xlsb/drawing_record.h"
#include "io/xlsb/dv_records.h"
#include "io/xlsb/dxf_uses_xlsb.h"
#include "io/xlsb/emission_plan.h"
#include "io/xlsb/external_link_writer.h"
#include "io/xlsb/ignored_error_records.h"
#include "io/xlsb/metadata_bin.h"
#include "io/xlsb/part_paths.h"
#include "io/xlsb/pivot_cache_ids.h"
#include "io/xlsb/pivot_part_plan.h"
#include "io/xlsb/print_records.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/scenario_records.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xlsb/sheet_writer.h"
#include "io/xlsb/slicer_records.h"
#include "io/xlsb/sst_writer.h"
#include "io/xlsb/styles_writer.h"
#include "io/xlsb/table_records.h"
#include "io/xlsb/user_book_views.h"
#include "io/xlsb/view_records.h"
#include "io/xlsb/web_publish_records.h"
#include "io/xlsb/workbook_bin_writer.h"
#include "io/xlsb/workbook_props_records.h"
#include "io/xml_utils.h"
#include "miniz.h"
#include "parser/ast.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "theme.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "workbook.h"
#include "workbook_format.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

void ReportDeferred(std::uint32_t* count, std::string_view kind, std::size_t items, std::size_t sheet_index) {
  if (items == 0U)
    return;
  const std::uint64_t total = static_cast<std::uint64_t>(*count) + items;
  *count = static_cast<std::uint32_t>(std::min<std::uint64_t>(total, std::numeric_limits<std::uint32_t>::max()));
  StructuredLog("xlsb.writer.deferred")
      .field("kind", kind)
      .field("count", static_cast<std::int64_t>(items))
      .field("sheet_index", static_cast<std::int64_t>(sheet_index))
      .warn();
}

// Retained `<workbook>` schema children no workbook.bin record carries; `customWorkbookViews` is counted per view by
// the custom-view plan, and names outside the schema sequence are extension markup.
std::size_t UnwrittenWorkbookChildren(const WorksheetRawExtensions& children) {
  std::size_t lost = 0U;
  for (const WorksheetRawChild& child : children) {
    const std::string_view name = raw_child_name(child);
    const bool in_schema = ooxml::workbook_child::slot_of(name) != ooxml::workbook_child::kCount;
    lost += in_schema && name != "customWorkbookViews" ? 1U : 0U;
  }
  return lost;
}

std::uint32_t ReportDeferredSheetFeatures(const Workbook& workbook, const XmlCustomViewPlan& custom_views) {
  std::uint32_t count = 0U;
  for (std::size_t i = 0; i < workbook.sheet_count(); ++i) {
    const Sheet& sheet = workbook.sheet(i);
    // A macro or dialog sheet of an .xlsx is written as a worksheet of its stored values.
    const bool kind_lost =
        sheet.is_opaque_ooxml_sheet() && !is_retained_binary_sheet(sheet) && !is_converted_chartsheet(sheet);
    ReportDeferred(&count, "sheet_kind", kind_lost ? 1U : 0U, i);
    ReportDeferred(&count, "auto_filter", unwritten_auto_filter_settings(sheet), i);
    // A chartsheet's print settings travel in its own part.
    const bool print_deferred =
        !sheet.is_opaque_ooxml_sheet() &&
        (has_deferred_print_settings(sheet.print_settings()) ||
         replaced_print_families(sheet.xlsb_tail().after_hyperlinks, sheet.print_settings()) != 0U);
    ReportDeferred(&count, "print_settings", print_deferred ? 1U : 0U, i);
    ReportDeferred(&count, "custom_sheet_views", custom_views.orphan_sheet_views[i], i);
    ReportDeferred(&count, "format_defaults", unwritable_format_default_count(sheet.format_defaults()), i);
    ReportDeferred(&count, "sheet_view", unwritten_sheet_view_count(sheet.view()), i);
    ReportDeferred(&count, "row_column_layout", unwritten_layout_count(sheet.layout()), i);
    ReportDeferred(&count, "sheet_protection", unwritten_sheet_protection(sheet.protection()), i);
    ReportDeferred(&count, "protected_ranges", unwritten_range_passwords(read_protected_ranges(sheet.raw_extensions())),
                   i);
    ReportDeferred(&count, "custom_properties", unwritten_custom_properties(sheet.raw_extensions()), i);
    ReportDeferred(&count, "cell_watches", unwritten_cell_watches(sheet.raw_extensions()), i);
    ReportDeferred(&count, "ignored_errors", unwritten_ignored_errors(sheet.raw_extensions()), i);
    ReportDeferred(&count, "scenarios", unwritten_scenarios(sheet.raw_extensions()), i);
    ReportDeferred(&count, "data_consolidation", unwritten_data_consolidates(sheet.raw_extensions()), i);
    ReportDeferred(&count, "web_publish_items", unwritten_web_publish_items(sheet.raw_extensions()), i);
    ReportDeferred(&count, "worksheet_extensions", unwritten_worksheet_extensions(sheet.ext_lst_xml()), i);
    ReportDeferred(&count, "conditional_format_extensions", unwritten_cf_extensions(sheet.conditional_formats()), i);
    ReportDeferred(&count, "conditional_format_attributes", unwritten_cf_attributes(sheet.conditional_formats()), i);
    ReportDeferred(&count, "data_validations", unwritten_validation_attributes(sheet.validations()), i);
    ReportDeferred(&count, "data_tables", unwritten_data_table_flags(sheet.data_tables()), i);
    ReportDeferred(&count, "worksheet_children",
                   unwritten_worksheet_children(sheet.raw_extensions(), sheet.unknown_relationships()), i);
  }
  ReportDeferred(&count, "custom_workbook_views", custom_views.refused_book_views, 0U);
  ReportDeferred(&count, "workbook_children", UnwrittenWorkbookChildren(workbook.raw_children()), 0U);
  // Workbook globals the BrtBookProtection / BrtFileSharing / BrtWbProp /
  // BrtBookView records cannot hold.
  std::vector<std::uint8_t> scratch;
  const auto book_protection = emit_book_protection(scratch, workbook.workbook_protection_xml());
  ReportDeferred(&count, "workbook_protection", book_protection && !book_protection.value() ? 1U : 0U, 0U);
  const auto file_sharing = emit_file_sharing(scratch, workbook.file_sharing_xml());
  ReportDeferred(&count, "file_sharing", file_sharing && !file_sharing.value() ? 1U : 0U, 0U);
  std::uint32_t name_attrs = 0U;
  for (const DefinedName& name : workbook.defined_names()) {
    name_attrs += unwritten_name_attrs(name);
  }
  ReportDeferred(&count, "defined_name_attributes", name_attrs, 0U);
  const bool wb_prop_carried = emit_wb_prop(scratch, workbook.workbook_pr_xml(), workbook.date1904());
  ReportDeferred(&count, "workbook_properties", wb_prop_carried ? 0U : 1U, 0U);
  const bool file_version_carried = emit_file_version(scratch, workbook.file_version_xml());
  ReportDeferred(&count, "file_version", file_version_carried ? 0U : 1U, 0U);
  const bool calc_features_deferred =
      workbook.calc_features().empty() ? workbook.workbook_ext_lst_xml().find(kCalcFeaturesExtUri) != std::string::npos
                                       : calc_props_are_default(calc_props_for_save(workbook));
  ReportDeferred(&count, "calc_features", calc_features_deferred ? 1U : 0U, 0U);
  const bool book_views_carried =
      emit_book_views(scratch, workbook.book_views_xml(), workbook.active_sheet(), workbook.sheet_count());
  ReportDeferred(&count, "book_views", book_views_carried ? 0U : 1U, 0U);
  // An .xlsx slicer part has no binary form here and is left out.
  std::size_t xml_slicers = 0U;
  for (const PassthroughPart& part : workbook.passthrough_parts()) {
    xml_slicers += is_xml_slicer_part(part.path) && strings::starts_with(part.path, "xl/slicers/") ? 1U : 0U;
  }
  ReportDeferred(&count, "slicers", xml_slicers, 0U);
  // A custom table style of a form not measured (usable by both tables and PivotTables, or with an element that
  // names no dxf or an unknown type) is left out of styles.bin.
  const std::vector<CustomTableStyle>& custom_styles = workbook.styles().table_styles.styles;
  ReportDeferred(
      &count, "table_styles",
      static_cast<std::size_t>(std::count_if(custom_styles.begin(), custom_styles.end(),
                                             [](const CustomTableStyle& s) { return !table_style_is_written(s); })),
      0U);
  return count;
}

/// Whether the model drawing of `sheet` (which has a target) can be linked
/// from the sheet. A missing part is a dropped relationship; a part the XLSB
/// package cannot carry, or a tail the record cannot be spliced into, is a
/// deferred drawing.
bool DrawingIsLinkable(const Workbook& wb, const Sheet& sheet, std::size_t sheet_index, WriteDiagnostics* diagnostics) {
  const std::string& target = sheet.drawing_rel_target();
  const PassthroughPart* part = ooxml::is_safe_part_name(target) ? ooxml::find_passthrough_part(wb, target) : nullptr;
  if (part == nullptr) {
    RecordDroppedRelationship("xlsb.writer.sheet_rel_skipped", kRelDrawing, target, diagnostics);
    return false;
  }
  const std::string_view xml(reinterpret_cast<const char*>(part->bytes.data()), part->bytes.size());
  if (part->content_type != kCtDrawing || !drawing_frames_are_writable(xml) ||
      !scan_drawing_records(sheet.xlsb_tail().after_hyperlinks).parsed) {
    ReportDeferred(&diagnostics->deferred_feature_count, "drawings", 1U, sheet_index);
    return false;
  }
  return true;
}

/// Smallest `rId<N>` not in `taken`.
std::string FreshRelId(const std::unordered_set<std::string>& taken) {
  for (std::size_t n = 1U;; ++n) {
    std::string id = rel_id_text(n);
    if (taken.count(id) == 0U) {
      return id;
    }
  }
}

// The metadata part the package ships: whether it is generated, which
// cell-metadata entry a spill anchor's `BrtCellMeta` record must name, and
// the rich values (errors and opaque ones) the cells' `BrtValueMeta` records name.
//
// `ifmd` is 1-based, and 0 means no anchor may emit a `BrtCellMeta` record at
// all: either the workbook has no spill anchors, or the metadata part that
// ships is a retained passthrough whose dynamic-array entry could not be
// identified. Both the index and the part are decided here, once, so the
// worksheet bodies and the package can never disagree about which entry a
// cell names. A retained part carries a numbering of its own, so no rich
// value is generated over it.
struct MetadataPlan {
  bool generate_part = false;
  bool dynamic_arrays = false;
  std::uint32_t ifmd = 0;
  /// A verbatim `xl/metadata.xml` converted to records, written as the part when set.
  const std::vector<std::uint8_t>* converted = nullptr;
  RichErrorTable rich;
  /// The regenerated `richValueRel` pair and the read parts the save leaves out.
  RichValueRelPlan rich_rels;
};

MetadataPlan BuildMetadataPlan(const Workbook& wb, const std::vector<std::vector<bool>>& written_pivots,
                               const std::vector<std::uint8_t>* converted) {
  MetadataPlan plan;
  plan.dynamic_arrays = has_dynamic_array_formula(wb);
  // The first passthrough part wins the path; `BuildEmissionPlan` drops any
  // later duplicate, so that is the one whose numbering ships.
  const PassthroughPart* retained = nullptr;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path == kMetadataBinPath) {
      retained = &part;
      break;
    }
  }
  // A blocked pivot's anchor is written plain unless its table part is written.
  plan.rich = build_rich_value_table(wb, &written_pivots);
  if (converted != nullptr) {
    // The kept rich values number the cells' vms; the converted part carries its own XLDAPR entry.
    assert(plan.rich.values.empty());
    plan.converted = converted;
    plan.generate_part = true;
    plan.ifmd = xldapr_cell_metadata_index(ByteSpan{converted->data(), converted->size()});
    return plan;
  }
  if (retained == nullptr) {
    plan.rich_rels = plan_rich_value_rels(wb, plan.rich);
    plan.generate_part = plan.dynamic_arrays || !plan.rich.empty();
    plan.ifmd = plan.dynamic_arrays ? 1U : 0U;  // The generated part's XLDAPR entry comes first.
    return plan;
  }
  // A retained part keeps the rich values verbatim, and the table lists only the cells' vms.
  assert(plan.rich.values.empty());
  if (plan.dynamic_arrays) {
    // A retained part carries its own numbering, and its first entry is not
    // necessarily the dynamic-array one — it may hold rich-value or
    // cube-function metadata instead, or no dynamic-array type at all.
    plan.ifmd = xldapr_cell_metadata_index(ByteSpan{retained->bytes.data(), retained->bytes.size()});
  }
  return plan;
}

/// The streams this save writes that can name a model dxf. The kept
/// passthrough parts among them are copied into `copies`, by path, and written
/// from there; a retained table part's copy drops the cell-style names the
/// file `style_plan` writes does not name.
XlsbEmission DxfStreams(const Workbook& wb, std::vector<std::vector<std::uint8_t>>& sheet_bodies, EmissionPlan& plan,
                        const CellStyleSavePlan& style_plan,
                        std::unordered_map<std::string, std::vector<std::uint8_t>>& copies) {
  XlsbEmission emission;
  std::vector<std::uint32_t> table_parts(sheet_bodies.size(), 0U);
  std::uint32_t loose_tables = 0;
  for (std::size_t i = 0; i < sheet_bodies.size(); ++i) {
    // Records before BrtEndSheetData are cells, which carry no dxf slot.
    const std::size_t tail =
        find_record_offset(sheet_bodies[i], static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheetData));
    emission.streams.push_back(
        XlsbDxfStream{&sheet_bodies[i], tail, DxfPartKey{static_cast<std::int32_t>(i), DxfPartType::kWorksheet, 0U}});
    for (XlsbTablePart& table : plan.sheet_tables[i]) {
      emission.streams.push_back(XlsbDxfStream{
          &table.bytes, 0U, DxfPartKey{static_cast<std::int32_t>(i), DxfPartType::kTable, table_parts[i]++}});
    }
  }
  // A table the bridge wrote names model dxfs and is renumbered with the rest; one kept verbatim pins the list.
  for (std::size_t i = 0; i < plan.sheet_pivots.size(); ++i) {
    for (EmissionPlan::PivotTablePart& pivot : plan.sheet_pivots[i]) {
      if (pivot.verbatim) {
        emission.retained_pivot = true;
      } else {
        emission.streams.push_back(XlsbDxfStream{
            &pivot.bytes, 0U,
            DxfPartKey{static_cast<std::int32_t>(i), DxfPartType::kPivot, static_cast<std::uint32_t>(pivot.index)}});
      }
    }
  }
  for (const PassthroughPart* part : plan.passthrough_kept) {
    if (part->retained_origin == PassthroughPart::RetainedOrigin::kPivotTable ||
        (strings::starts_with(part->path, "xl/pivotTables/") && strings::ends_with(part->path, ".bin"))) {
      emission.retained_pivot = true;
    } else if (part->path == kStylesBinPath) {
      emission.raw_styles = &(copies[part->path] = escape_styles_bin_num_fmts(
                                  drop_builtin_named_table_styles(part->bytes), wb.excel_profile().locale));
    } else if (strings::starts_with(part->path, "xl/tables/") && strings::ends_with(part->path, ".bin")) {
      std::vector<std::uint8_t>& copy = copies[part->path];
      if (std::optional<std::vector<std::uint8_t>> reencoded =
              drop_unsaved_table_cell_styles(part->bytes, style_plan)) {
        copy = std::move(*reencoded);
      } else {
        copy = part->bytes;
      }
      XlsbDxfStream stream{&copy, 0U, DxfPartKey{-1, DxfPartType::kTable, 0U}};
      for (std::size_t i = 0; i < wb.sheet_count() && stream.part.sheet < 0; ++i) {
        for (const UnknownRelationship& rel : wb.sheet(i).unknown_relationships()) {
          if (rel.target == part->path) {
            stream.part = DxfPartKey{static_cast<std::int32_t>(i), DxfPartType::kTable, table_parts[i]++};
            break;
          }
        }
      }
      if (stream.part.sheet < 0) {
        stream.part.ordinal = loose_tables++;
      }
      emission.streams.push_back(stream);
    }
  }
  return emission;
}

Expected<XlsbWriteResult, Error> WriteXlsbPackage(const Workbook& workbook) {
  const std::size_t sheet_count = workbook.sheet_count();
  if (sheet_count == 0) {
    return make_error(FormulonErrorCode::kInvalidArgument, "Workbook has zero sheets", kWriteXlsbContext);
  }

  // Pre-pass: emit each sheet body so we know whether the SST will be
  // non-empty. We hold the resulting bytes until after we write the
  // envelope so the order of `mz_zip_writer_add_mem` calls matches
  // what the reader expects (it does not, but we keep symmetry with
  // `write_ooxml`).
  // Ordered sheet-name list: the Ptg encoder maps a qualified
  // reference's sheet to its 0-based `ixti` through this list.
  std::vector<std::string> sheet_names = sheet_names_of(workbook);

  // PtgName record order: every genuine defined name plus every
  // future-function callee / `NameRef` any cell's formula needs, built
  // once so `ilbl` assignments are shared between the sheet bodies below
  // and the `BrtName` table `BuildWorkbookBin` emits into
  // `xl/workbook.bin`. The name -> `ilbl` map itself is per sheet: which
  // record a bare name resolves to depends on the sheet the formula sits
  // on (see `BuildNameTableForScope`).
  // Sheet-independent, so computed once for the name table and every sheet.
  const std::vector<NameShape> defined_shapes = defined_name_shapes(workbook);
  std::vector<OrderedName> ordered_names;

  // ExternSheet table: every distinct sheet-qualified reference span
  // (single- or multi-sheet) any cell or defined-name formula needs an
  // `ixti` for, built once so the assignment is shared between the
  // sheet bodies below and the `BrtExternSheet` record `BuildWorkbookBin`
  // emits into `xl/workbook.bin`. `ordered_names` is filled by the same walk of the sheet formulas.
  ASSIGN_OR_RETURN(auto sheet_ranges_or, BuildNameAndSheetRangeTables(workbook, sheet_names, ordered_names));
  const SheetRangeTable& sheet_ranges = sheet_ranges_or;
  const HostFunctionRecalc host = workbook_host_recalc(workbook);

  SharedStrings sst;
  for (std::size_t i = 0; i < sheet_count; ++i) {
    if (is_retained_binary_sheet(workbook.sheet(i))) {
      PinOpaqueSheetStrings(workbook, workbook.sheet(i), sst);
    }
  }
  WriteDiagnostics diagnostics;
  // Generated parts are numbered clear of the parts the save writes verbatim, which keep their paths; a part the
  // save leaves out holds nothing.
  const std::unordered_set<std::string> left_out = left_out_pivot_parts(workbook, &diagnostics);
  io::PartNumberAllocator part_numbers;
  io::HoldVerbatimParts(workbook, left_out, part_numbers);
  // The pivot plan decides which blocked pivots keep their anchor's rich value, so it precedes the metadata plan.
  EmissionPlan pivots;
  const PivotPartOutcome pivot_outcome =
      plan_pivot_parts(workbook, BuildLaterFunctionTable(ordered_names), part_numbers, pivots);
  ASSIGN_OR_RETURN(const VerbatimMetadataConversion metadata_conversion,
                   convert_verbatim_metadata(workbook, WorkbookFormat::Xlsb));
  const MetadataPlan metadata = BuildMetadataPlan(workbook, pivot_outcome.written,
                                                  metadata_conversion.bytes ? &*metadata_conversion.bytes : nullptr);
  std::uint32_t downgraded_formula_count = 0;
  const XmlCustomViewPlan custom_views = plan_xml_custom_views(workbook);
  diagnostics.deferred_feature_count += ReportDeferredSheetFeatures(workbook, custom_views);
  if (metadata_conversion.dropped) {
    RecordDroppedPart("xlsb.writer.passthrough_dropped", "xl/metadata.xml", "rich_value_metadata_unconvertible",
                      &diagnostics);
  }
  if (const std::string_view reason = rich_value_fallback_reason(workbook); !reason.empty()) {
    // The rich values go out verbatim with each cell's vm; a rich error saved plain or a dropped metadata part is lost.
    StructuredLog("xlsb.writer.rich_values_kept_verbatim").field("reason", reason).warn();
    if (metadata.rich.plain_rich_errors || metadata_conversion.dropped) {
      ++diagnostics.deferred_feature_count;
    }
  }
  std::vector<std::vector<std::uint8_t>> sheet_bodies;
  sheet_bodies.reserve(sheet_count);
  // Table parts are generated from the model, numbered clear of every part
  // the package already carries. A table on a missing sheet fails the save,
  // as it does for `.xlsx`.
  RETURN_IF_ERROR(check_tables_have_sheets(workbook, kWriteXlsbContext));
  for (std::size_t i = 0; i < pivot_outcome.lost_tables.size(); ++i) {
    ReportDeferred(&diagnostics.deferred_feature_count, "pivot_tables", pivot_outcome.lost_tables[i], i);
  }
  ReportDeferred(&diagnostics.deferred_feature_count, "pivot_caches", pivot_outcome.lost_caches, 0U);
  // An .xlsx source's pivot parts the reader left unmodelled have no binary form and are left out.
  for (std::size_t i = 0; i < sheet_count; ++i) {
    std::size_t xml_tables = 0U;
    for (const UnknownRelationship& rel : workbook.sheet(i).unknown_relationships()) {
      const PassthroughPart* part = rel.type == kRelPivotTable && !rel.target_external
                                        ? ooxml::find_passthrough_part(workbook, rel.target)
                                        : nullptr;
      xml_tables += part != nullptr && is_xml_pivot_content_type(part->content_type) ? 1U : 0U;
    }
    ReportDeferred(&diagnostics.deferred_feature_count, "pivot_tables", xml_tables, i);
  }
  ReportDeferred(&diagnostics.deferred_feature_count, "pivot_caches",
                 static_cast<std::size_t>(std::count_if(
                     workbook.passthrough_parts().begin(), workbook.passthrough_parts().end(),
                     [](const PassthroughPart& part) { return part.content_type == kCtPivotCacheDefinition; })),
                 0U);
  // The named cell styles styles.bin writes and the names table parts may keep.
  // A retained styles.bin that passes through is the only style table in the file, so every part written beside it
  // takes its stored names, indices and phonetic settings; only a regenerated one takes the save plans.
  const bool styles_regenerated = xlsb_styles_regenerated(workbook);
  ReportDeferred(&diagnostics.deferred_feature_count, "styles",
                 styles_regenerated ? unwritten_styles(workbook.styles()) : 0U, 0U);
  NumFmtSavePlan num_fmt_plan(workbook);
  const CellStyleSavePlan style_plan =
      styles_regenerated ? build_cell_style_save_plan(workbook.styles(), collect_used_cell_xfs(workbook),
                                                      workbook.excel_profile(), &num_fmt_plan.moved_ids())
                         : stored_cell_style_save_plan(workbook.styles(), workbook.excel_profile());
  num_fmt_plan.declare_records(workbook, &style_plan);
  const FontSavePlan font_plan = build_font_save_plan(workbook);
  // Notes, their VML drawing and threads, planned as the xlsx writer plans them.
  std::vector<const PassthroughPart*> source_passthrough;
  for (const PassthroughPart& part : workbook.passthrough_parts()) {
    source_passthrough.push_back(&part);
  }
  io::PassthroughPathIndex source_passthrough_index;
  source_passthrough_index.reset(source_passthrough);
  std::vector<std::string> sheet_paths = claim_sheet_paths(workbook, part_numbers);
  std::vector<io::EmissionPlan::CommentsPlan> comment_parts =
      plan_comment_parts(workbook, source_passthrough, source_passthrough_index, ".bin", part_numbers);
  std::vector<EmissionPlan::CommentRelIds> comment_rids(sheet_count);
  std::vector<std::vector<CellComment>> written_notes(sheet_count);
  const CellStyleSavePlan* sheet_style_plan = styles_regenerated ? &style_plan : nullptr;
  const std::optional<PhoneticProperties> absent_phonetic =
      styles_regenerated ? font_plan.absent_sheet_phonetic() : std::nullopt;
  std::vector<std::vector<XlsbTablePart>> sheet_tables(sheet_count);
  std::vector<std::vector<std::string>> sheet_hyperlink_rids;
  sheet_hyperlink_rids.reserve(sheet_count);
  std::vector<std::string> sheet_drawing_rids(sheet_count);
  std::vector<bool> sheet_owns_drawing(sheet_count, false);
  // One folder for the sheet bodies (display) and the sheet rels (target).
  const std::string_view book_directory = workbook.location() && workbook.location()->directory
                                              ? std::string_view(*workbook.location()->directory)
                                              : std::string_view{};
  // The formulas saved as recalculated on open (fAlwaysCalc) beyond what their formula says.
  const std::vector<Workbook::SavedRecalcMarks> recalc_marks = workbook.saved_recalc_marks();
  // Tab colours store a theme colour's rendered value beside its index.
  const LoadedTheme theme = workbook.load_theme();
  const ColumnWidthModel column_width_model =
      resolve_column_width_model(workbook, workbook.excel_profile(), GeometryMode::kDisplay);
  for (std::size_t i = 0; i < sheet_count; ++i) {
    const NameTable sheet_name_table = BuildNameTableForScope(workbook, ordered_names, static_cast<std::int32_t>(i));
    std::unordered_set<std::string> taken_rel_ids;
    for (const UnknownRelationship& rel : workbook.sheet(i).unknown_relationships()) {
      taken_rel_ids.insert(rel.id);
    }
    sheet_hyperlink_rids.push_back(hyperlink_relationship_ids(workbook.sheet(i)));
    for (const std::string& rel_id : sheet_hyperlink_rids.back()) {
      taken_rel_ids.insert(rel_id);
    }
    std::uint32_t tables_lost = 0;
    sheet_tables[i] = encode_sheet_tables(
        workbook, i,
        FeatureFormulaWriteContext{sheet_names, sheet_ranges, sheet_name_table, workbook.excel_profile().host},
        style_plan, taken_rel_ids, part_numbers, &tables_lost);
    ReportDeferred(&diagnostics.deferred_feature_count, "tables", tables_lost, i);
    std::vector<std::string> table_rel_ids;
    for (const XlsbTablePart& table : sheet_tables[i]) {
      table_rel_ids.push_back(table.rel_id);
      taken_rel_ids.insert(table.rel_id);
    }
    for (EmissionPlan::PivotTablePart& pivot : pivots.sheet_pivots[i]) {
      pivot.rel_id = FreshRelId(taken_rel_ids);
      taken_rel_ids.insert(pivot.rel_id);
    }
    // The drawing id avoids retained ids, a suppressed drawing's included.
    sheet_owns_drawing[i] = !workbook.sheet(i).drawing_rel_target().empty();
    if (sheet_owns_drawing[i] && DrawingIsLinkable(workbook, workbook.sheet(i), i, &diagnostics)) {
      sheet_drawing_rids[i] = FreshRelId(taken_rel_ids);
      taken_rel_ids.insert(sheet_drawing_rids[i]);
    }
    if (comment_parts[i].numeric_id != 0U) {
      for (std::string* rid : {&comment_rids[i].vml, &comment_rids[i].comments, &comment_rids[i].threaded}) {
        *rid = FreshRelId(taken_rel_ids);
        taken_rel_ids.insert(*rid);
      }
      written_notes[i] = legacy_comments_with_stubs(workbook.sheet(i), workbook.excel_profile().locale);
    }
    if (is_retained_binary_sheet(workbook.sheet(i))) {
      // The part is copied as read; a body built here would intern its stored strings.
      sheet_bodies.emplace_back();
      continue;
    }
    ASSIGN_OR_RETURN(
        auto sheet_body_or,
        emit_sheet(
            workbook.sheet(i), host, workbook.excel_profile().host, sst, sheet_names, sheet_ranges, sheet_name_table,
            sheet_hyperlink_rids[i], default_column_width_chars(workbook.sheet(i), column_width_model),
            default_row_height_pt(workbook.sheet(i), column_width_model), &downgraded_formula_count, metadata.ifmd,
            name_shapes(workbook, i, defined_shapes), table_rel_ids, sheet_drawing_rids[i], sheet_owns_drawing[i],
            metadata.rich.vm_by_sheet.empty() ? nullptr : &metadata.rich.vm_by_sheet[i], book_directory,
            absent_phonetic, sheet_style_plan, comment_rids[i].vml, &recalc_marks[i], &custom_views.sheet_blocks[i],
            theme.theme, tab_selected_by_save(workbook, i), &workbook.styles().dxfs));
    sheet_bodies.push_back(std::move(sheet_body_or));
  }
  const bool emit_sst_part = !sst.empty();
  // The fonts of note and cell runs join the table, and so do those of the items a sheet kept as read names.
  std::vector<const std::vector<TextRun>*> text_runs = workbook_text_runs(workbook);
  for (const SharedStringEntry& entry : sst.entries()) {
    text_runs.push_back(&entry.format);
  }
  const RunFonts run_fonts(styles_regenerated ? font_plan.fonts() : workbook.styles().fonts, text_runs);

  auto plan_or = BuildEmissionPlan(workbook, emit_sst_part, metadata.generate_part, !metadata.rich.empty(),
                                   sheet_ranges.links.size(), std::move(comment_parts), std::move(sheet_paths),
                                   left_out, &diagnostics);
  if (!plan_or) {
    return std::move(plan_or.error());
  }
  EmissionPlan plan = plan_or.take();
  plan.converted_metadata = metadata.converted != nullptr;
  // A read `richValueRel` pair is superseded by the regenerated one, and a
  // media part only rich values referenced goes when they no longer do.
  if (!metadata.rich_rels.parts.empty() || !metadata.rich_rels.skipped.empty()) {
    std::vector<const PassthroughPart*>& kept = plan.passthrough_kept;
    kept.erase(std::remove_if(kept.begin(), kept.end(),
                              [&metadata](const PassthroughPart* part) {
                                return metadata.rich_rels.skipped.count(part->path) != 0U;
                              }),
               kept.end());
    for (const PassthroughPart& part : metadata.rich_rels.parts) {
      kept.push_back(&part);
    }
    plan.passthrough_path_index.reset(kept);
  }
  plan.sheet_tables = std::move(sheet_tables);
  plan.pivot_caches = std::move(pivots.pivot_caches);
  plan.sheet_pivots = std::move(pivots.sheet_pivots);
  plan.sheet_drawing_rids = std::move(sheet_drawing_rids);
  plan.sheet_owns_drawing = std::move(sheet_owns_drawing);
  plan.sheet_comment_rids = std::move(comment_rids);
  plan.book_directory = std::string(book_directory);
  // Every stream above names dxfs by model index; the save keeps the dxfs
  // they name and renumbers every slot, unless a stream it cannot rewrite
  // pins the table as it is.
  std::unordered_map<std::string, std::vector<std::uint8_t>> dxf_copies;
  XlsbEmission dxf_emission = DxfStreams(workbook, sheet_bodies, plan, style_plan, dxf_copies);
  const DxfUseSet dxf_uses = collect_xlsb_dxf_uses(workbook, dxf_emission);
  const DxfSavePlan dxf_plan = build_dxf_save_plan(workbook.styles().dxfs.size(), dxf_uses.uses, dxf_uses.blocked,
                                                   static_cast<std::int32_t>(workbook.active_sheet()));
  // A pass-through styles.bin keeps its dxfs as stored unless the dxf references changed since load; then its dxf
  // list is renumbered in place with every stream, and the rest of the part stays as stored.
  if (!dxf_uses.blocked && (styles_regenerated || xlsb_dxf_references_changed(workbook))) {
    RETURN_IF_ERROR(apply_xlsb_dxf_plan(dxf_emission, dxf_plan));
  }
  const std::vector<const ExternalLinkRecord*> links = written_external_links(workbook);
  std::vector<std::string> link_rel_ids;
  link_rel_ids.reserve(links.size());
  for (std::size_t i = 0; i < links.size(); ++i) {
    link_rel_ids.push_back(rel_id_text(sheet_count + i + 1U));
  }

  ZipWriterGuard writer;
  if (!writer.init()) {
    return ZipWriteError(writer.get(), "miniz mz_zip_writer_init_heap failed", kWriteXlsbContext);
  }

  // Every part goes through one path guard, so two writes at one path fail the save instead of shadowing an entry.
  std::unordered_set<std::string> written_paths;
  // 1. [Content_Types].xml
  RETURN_IF_ERROR(AddPart(writer.get(), "[Content_Types].xml", BuildContentTypes(workbook, plan), &written_paths));
  // 2. _rels/.rels
  RETURN_IF_ERROR(
      AddPart(writer.get(), kPackageRelsPath,
              BuildPackageRels(workbook, kWorkbookBinPath, plan.passthrough_kept, plan.passthrough_path_index,
                               "xlsb.writer.package_rel_skipped", &diagnostics),
              &written_paths));
  // 3. xl/_rels/workbook.bin.rels
  // Passthrough parts (styles.bin, theme, metadata, sharedStrings) are only
  // discoverable through workbook relationships; BuildWorkbookRels emits a rel
  // for each part actually present so none dangle on reload.
  std::vector<std::pair<std::string, std::string>> workbook_rel_ids;
  RETURN_IF_ERROR(AddPart(
      writer.get(), kWorkbookBinRelsPath,
      BuildWorkbookRels(sheet_count, emit_sst_part, plan, workbook, link_rel_ids, &diagnostics, &workbook_rel_ids),
      &written_paths));
  // 4. xl/workbook.bin
  {
    ASSIGN_OR_RETURN(auto wb_bytes, BuildWorkbookBin(workbook, ordered_names, defined_shapes, sheet_ranges, sheet_names,
                                                     link_rel_ids));
    ReportDeferred(&diagnostics.deferred_feature_count, "custom_workbook_views",
                   splice_book_user_views(wb_bytes, workbook, custom_views.book_records), 0U);
    splice_book_pivot_cache_ids(wb_bytes, book_pivot_cache_ids(workbook.xlsb_pivot_cache_ids(), plan),
                                workbook_rel_ids);
    splice_book_slicer_cache_ids(wb_bytes, workbook.xlsb_book_frt(), workbook_rel_ids);
    RETURN_IF_ERROR(AddPartBytes(writer.get(), kWorkbookBinPath, wb_bytes, &written_paths));
  }
  // 4b. xl/styles.bin, when the source was not already an XLSB package with
  // an opaque style payload to preserve.  Its relationship is emitted above
  // in lockstep with this part.
  if (plan.has_generated_styles) {
    ASSIGN_OR_RETURN(
        const std::vector<std::uint8_t> styles_bytes,
        write_styles_bin(workbook.styles(), &dxf_plan, &style_plan, &font_plan, &run_fonts.appended(), &num_fmt_plan));
    RETURN_IF_ERROR(AddPartBytes(writer.get(), kStylesBinPath, styles_bytes, &written_paths));
  }
  // 4c. xl/metadata.bin for dynamic-array spill anchors and rich values, with
  // the rich values themselves. The worksheet BrtCellMeta / BrtValueMeta
  // records and workbook relationships are emitted in lockstep.
  if (metadata.converted != nullptr) {
    RETURN_IF_ERROR(AddPartBytes(writer.get(), kMetadataBinPath, *metadata.converted, &written_paths));
  } else if (plan.has_generated_metadata) {
    const std::vector<std::uint8_t> metadata_bytes =
        build_metadata_bin(metadata.dynamic_arrays, metadata.rich.values.size(), metadata.rich.pictures_first);
    RETURN_IF_ERROR(AddPartBytes(writer.get(), kMetadataBinPath, metadata_bytes, &written_paths));
  }
  if (plan.has_generated_rich_values) {
    RETURN_IF_ERROR(AddPart(writer.get(), kRdRichValuePartPath, serialize_rdrichvalue(metadata.rich), &written_paths));
    RETURN_IF_ERROR(AddPart(writer.get(), kRdRichValueStructurePartPath, serialize_rdrichvaluestructure(metadata.rich),
                            &written_paths));
    RETURN_IF_ERROR(
        AddPart(writer.get(), kRdRichValueTypesPartPath, std::string(rich_value_types_xml()), &written_paths));
  }
  // 5. xl/worksheets/sheet<N>.bin, plus its rels when the sheet's retained
  // records reference other parts (hyperlinks, drawings, table definitions).
  for (std::size_t i = 0; i < sheet_count; ++i) {
    if (is_retained_binary_sheet(workbook.sheet(i))) {
      continue;
    }
    // A chartsheet read from an .xlsx is written as the records its `<chartsheet>` states, with its sheet's tab
    // colour and view, and its relationships.
    if (is_converted_chartsheet(workbook.sheet(i))) {
      const std::string& converted = plan.sheet_paths[i];
      const std::string& xml_path = workbook.sheet(i).opaque_ooxml_part_path();
      const PassthroughPart* xml = source_passthrough_index.find(source_passthrough, xml_path);
      if (xml == nullptr) {
        return make_error(FormulonErrorCode::kIoWriteFailed, "opaque sheet has no passthrough payload",
                          std::string(kWriteXlsbContext) + " part=" + xml_path);
      }
      const std::string_view stored_xml(reinterpret_cast<const char*>(xml->bytes.data()), xml->bytes.size());
      ASSIGN_OR_RETURN(const ChartsheetBin chartsheet,
                       chartsheet_records_from_xml(
                           chartsheet_xml_with_settings(
                               chartsheet_xml_with_tab_color(stored_xml, workbook.sheet(i).print_settings().tab_color),
                               workbook.sheet(i), chartsheet_protection_from_xml(stored_xml)),
                           theme.theme));
      SheetView view = workbook.sheet(i).view();
      view.tab_selected = view.tab_selected || tab_selected_by_save(workbook, i);
      RETURN_IF_ERROR(
          AddPartBytes(writer.get(), converted,
                       chartsheet_records_with_view(ByteSpan{chartsheet.bytes.data(), chartsheet.bytes.size()},
                                                    chartsheet_view_of(view)),
                       &written_paths));
      if (const PassthroughPart* rels =
              source_passthrough_index.find(source_passthrough, ooxml::rels_path_for_part(xml_path))) {
        RETURN_IF_ERROR(AddPartBytes(writer.get(), ooxml::rels_path_for_part(converted), rels->bytes, &written_paths));
      }
      if (chartsheet.unconverted != 0U) {
        StructuredLog("xlsb.writer.chartsheet_left_out")
            .field("sheet", std::string_view(workbook.sheet(i).name()))
            .field("count", static_cast<int64_t>(chartsheet.unconverted))
            .warn();
        diagnostics.deferred_feature_count += chartsheet.unconverted;
      }
      continue;
    }
    RETURN_IF_ERROR(AddPartBytes(writer.get(), plan.sheet_paths[i], sheet_bodies[i], &written_paths));
    for (const XlsbTablePart& table : plan.sheet_tables[i]) {
      RETURN_IF_ERROR(AddPartBytes(writer.get(), table.path, table.bytes, &written_paths));
    }
    for (const EmissionPlan::PivotTablePart& pivot : plan.sheet_pivots[i]) {
      RETURN_IF_ERROR(AddPartBytes(writer.get(), pivot.path, pivot.bytes, &written_paths));
      const std::string& definition = plan.pivot_caches[pivot.cache].definition_path;
      RETURN_IF_ERROR(
          AddPart(writer.get(), ooxml::rels_path_for_part(pivot.path),
                  BuildSingleRelationshipRels(kRelPivotCacheDefinition, TargetRelativeToPart(pivot.path, definition)),
                  &written_paths));
    }
    const std::string sheet_rels =
        BuildSheetRels(workbook.sheet(i), plan, plan.sheet_tables[i], sheet_hyperlink_rids[i],
                       plan.sheet_owns_drawing[i], plan.sheet_drawing_rids[i], &diagnostics, &plan.comments_by_sheet[i],
                       &plan.sheet_comment_rids[i], &plan.sheet_pivots[i]);
    if (!sheet_rels.empty()) {
      RETURN_IF_ERROR(
          AddPart(writer.get(), ooxml::rels_path_for_part(plan.sheet_paths[i]), sheet_rels, &written_paths));
    }
    // The sheet's notes, their VML drawing (the source bytes while current) and its threads.
    const io::EmissionPlan::CommentsPlan& notes = plan.comments_by_sheet[i];
    if (notes.numeric_id == 0U) {
      continue;
    }
    const Sheet& sheet = workbook.sheet(i);
    if (!notes.comments_path.empty()) {
      ASSIGN_OR_RETURN(const std::vector<std::uint8_t> comments_bytes,
                       write_comments_bin(std::move(written_notes[i]), i, run_fonts));
      RETURN_IF_ERROR(AddPartBytes(writer.get(), notes.comments_path, comments_bytes, &written_paths));
    }
    if (notes.vml_source != nullptr) {
      RETURN_IF_ERROR(AddPartBytes(writer.get(), notes.vml_path, notes.vml_source->bytes, &written_paths));
    } else {
      RETURN_IF_ERROR(AddPart(
          writer.get(), notes.vml_path,
          write_vml_drawing(sheet.comment_shapes(), notes.numeric_id, sheet.comment_vml_extra_xml()), &written_paths));
    }
    if (!notes.threaded_path.empty()) {
      RETURN_IF_ERROR(AddPart(writer.get(), notes.threaded_path, write_threaded_comments(sheet.threaded_comments()),
                              &written_paths));
    }
  }
  if (plan.generated_persons) {
    RETURN_IF_ERROR(
        AddPart(writer.get(), std::string(kPersonsPartPath), write_persons(workbook.persons()), &written_paths));
  }
  // 5a. The pivot caches the tables above draw from, each definition related to its records, if it saves them.
  for (const EmissionPlan::PivotCachePart& cache : plan.pivot_caches) {
    RETURN_IF_ERROR(AddPartBytes(writer.get(), cache.definition_path, cache.definition, &written_paths));
    if (cache.records_path.empty()) {
      continue;
    }
    RETURN_IF_ERROR(AddPart(writer.get(), ooxml::rels_path_for_part(cache.definition_path),
                            BuildSingleRelationshipRels(
                                kRelPivotCacheRecords, TargetRelativeToPart(cache.definition_path, cache.records_path)),
                            &written_paths));
    RETURN_IF_ERROR(AddPartBytes(writer.get(), cache.records_path, cache.records, &written_paths));
  }
  // 5b. xl/externalLinks/externalLink<N>.bin and its rels, one per link, in
  // the order `BrtSupBookSrc` lists them.
  for (std::size_t i = 0; i < links.size(); ++i) {
    const std::vector<std::uint8_t> link_bytes = build_external_link_bin(workbook, *links[i], sheet_ranges.links[i]);
    RETURN_IF_ERROR(AddPartBytes(writer.get(), external_link_part_path(i + 1U), link_bytes, &written_paths));
    RETURN_IF_ERROR(AddPart(writer.get(), ExternalLinkRelsPath(i + 1U), build_external_link_rels(workbook, *links[i]),
                            &written_paths));
  }
  // 6. xl/sharedStrings.bin (conditional)
  if (emit_sst_part) {
    ASSIGN_OR_RETURN(auto sst_body, emit_sst(sst, run_fonts));
    RETURN_IF_ERROR(AddPartBytes(writer.get(), kSharedStringsBinPath, sst_body, &written_paths));
  }
  // 7. Passthrough parts. Chart caches are refreshed into replacement bytes;
  // the model is untouched.
  std::vector<PassthroughPart> refreshed = refreshed_chart_parts(workbook);
  if (!links.empty()) {
    chart_ref::respell_saved_book_indices(workbook, chart_book_places(sheet_ranges), refreshed);
  }
  const io::PassthroughPartIndex refreshed_index(refreshed);
  const std::vector<PassthroughPart> restated = restated_chartsheet_parts(workbook);
  const io::PassthroughPartIndex restated_index(restated);
  for (const PassthroughPart* part : plan.passthrough_kept) {
    // Never emit a traversal-shaped part name, even if one reached the model
    // through a path other than the reader (which already rejects them).
    if (!ooxml::is_safe_part_name(part->path)) {
      return make_error(FormulonErrorCode::kIoZipSlip, "passthrough part name escapes package root; refusing to write",
                        std::string(kWriteXlsbContext) + " part=" + part->path);
    }
    // Retained bytes must not silently drop a mutation made since load.
    if (auto fresh = CheckRetainedPartFreshness(workbook, *part); !fresh) {
      return std::move(fresh.error());
    }
    const PassthroughPart* replacement = refreshed_index.find(part->path);
    if (replacement == nullptr) {
      replacement = restated_index.find(part->path);
    }
    const auto copy = dxf_copies.find(part->path);
    const auto& part_bytes = copy != dxf_copies.end() ? copy->second
                             : replacement != nullptr ? replacement->bytes
                                                      : part->bytes;
    RETURN_IF_ERROR(AddPartBytes(writer.get(), part->path, part_bytes, &written_paths));
  }

  ASSIGN_OR_RETURN(auto bytes, FinalizeArchive(writer, kWriteXlsbContext));
  diagnostics.downgraded_formula_count = downgraded_formula_count;
  SettleDroppedRelationships(diagnostics);
  return XlsbWriteResult{std::move(bytes), diagnostics};
}

}  // namespace

Expected<XlsbWriteResult, Error> write_xlsb_with_result(const Workbook& workbook) {
  return with_xml_memory([&] { return WriteXlsbPackage(workbook); });
}

Expected<std::vector<std::uint8_t>, Error> write_xlsb(const Workbook& workbook) {
  ASSIGN_OR_RETURN(auto result, write_xlsb_with_result(workbook));
  return std::move(result.bytes);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
