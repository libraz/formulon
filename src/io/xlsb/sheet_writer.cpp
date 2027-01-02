//
// Implementation of the per-sheet XLSB stream emitter. See
// `io/xlsb/sheet_writer.h` for the contract.

#include "io/xlsb/sheet_writer.h"

#include <algorithm>
#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "cell_style_save_plan.h"
#include "cf/cf_types.h"
#include "hyperlink_address.h"
#include "io/cf_layout.h"
#include "io/cf_merge.h"
#include "io/cf_writer.h"
#include "io/dv_overlay.h"
#include "io/dynamic_array_formula.h"
#include "io/ooxml_writer_cell.h"
#include "io/protection_xml.h"
#include "io/shared_formula_groups.h"
#include "io/stored_cell_error.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/cell_watch_records.h"
#include "io/xlsb/cell_writer.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/custom_property_records.h"
#include "io/xlsb/data_consolidate_records.h"
#include "io/xlsb/drawing_record.h"
#include "io/xlsb/dv_records.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/hyperlink_records.h"
#include "io/xlsb/ignored_error_records.h"
#include "io/xlsb/print_records.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/scenario_records.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xlsb/sheet_record_flags.h"
#include "io/xlsb/sparkline_records.h"
#include "io/xlsb/sst_writer.h"
#include "io/xlsb/table_records.h"
#include "io/xlsb/view_records.h"
#include "io/xlsb/web_publish_records.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "style_resolve.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// BrtRowHdr miyRw is a u16 of twips.
// @limit: format
constexpr double kMaxRowHeightTwips = 65535.0;
// BrtColInfo coldx in 1/256 characters, held to Excel's 255.99-character column.
// @limit: excel
constexpr double kMaxColumnWidth256 = 65535.0;

/// True when the stored cell at `(row, col)` writes no record: the .xlsx
/// writer's `CellIsEmitted` rule under the same style plan and merges, so an
/// explicit default is a `BrtCellBlank` only where it overrides a row or
/// column format.
bool IsEmptySlot(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Cell& cell,
                 const CellStyleSavePlan* style_plan, MergedCellIndex& merged_cells) {
  const bool merged = !merged_cells.empty() && merged_cells.covers(row, col);
  return !CellIsEmitted(sheet, row, col, cell, style_plan, merged, merged && merged_cells.covers_member(row, col));
}

/// Adds columns `[first, end)` to a row's spans, which `add_col` keeps per
/// 1,024-column segment: each segment the piece crosses gains its clipped ends.
template <typename AddCol>
void AddPieceToSpans(std::uint32_t first, std::uint64_t end, AddCol&& add_col) {
  for (std::uint64_t seg_first = first; seg_first < end;) {
    const std::uint64_t seg_end = std::min<std::uint64_t>(end, (seg_first / 1024U + 1U) * 1024U);
    add_col(static_cast<std::uint32_t>(seg_first));
    add_col(static_cast<std::uint32_t>(seg_end - 1U));
    seg_first = seg_end;
  }
}

/// First and last emitted column within one 1,024-column segment of a row.
struct ColSpan {
  std::uint32_t segment;
  std::uint32_t first;
  std::uint32_t last;
};

/// Widens `spans`, kept ordered by segment, to cover `col`.
void AddColToSpans(std::vector<ColSpan>& spans, std::uint32_t col) {
  const std::uint32_t segment = col / 1024U;
  std::size_t at = 0;
  while (at < spans.size() && spans[at].segment < segment) {
    ++at;
  }
  if (at < spans.size() && spans[at].segment == segment) {
    spans[at].first = std::min(spans[at].first, col);
    spans[at].last = std::max(spans[at].last, col);
    return;
  }
  spans.insert(spans.begin() + static_cast<std::ptrdiff_t>(at), ColSpan{segment, col, col});
}

/// Emits a `BrtRowHdr` for `row`. [MS-XLSB] §2.4.770 layout:
///   * rw         : u32 (0-based row index)
///   * iStyleRef  : u32 (row style xf index, or 0)
///   * miyRw      : u16 (row height in twips; a row without its own height
///                  carries `default_twips`, the sheet default as BrtWsFmtInfo
///                  stores it, as Excel writes it: Excel opens a file whose
///                  leading rows say 0 scrolled past them)
///   * flags1     : u8  (thickTop / thickBot bits)
///   * flags2     : u8  (outline / hidden / customHeight / fGhostDirty bits)
///   * fPhShow    : u8  (phonetic-guide default)
///   * ccolspan   : u32 (number of following BrtColSpan records)
///   * rgBrtColspan: repeated (colMic, colLast) u32 pairs
///
/// A row with cell records must describe every 1,024-column segment which
/// contains one.  Excel repairs a stream that claims `ccolspan == 0` while
/// following it with cells, even though our own permissive reader can decode
/// it.  An empty layout-only row legitimately has no spans.
///
/// The row style is written under the .xlsx `customFormat` rule
/// (`RowStyleIsWritten`), as its merged entry under `merge_format`.
void EmitRowHeader(std::vector<std::uint8_t>& dst, std::uint32_t row, const RowLayout* layout, bool default_hidden,
                   std::uint16_t default_twips, const std::vector<ColSpan>& spans, const CellStyleSavePlan* style_plan,
                   bool styled_column_crosses, bool merge_format) {
  const bool style_written =
      layout != nullptr && RowStyleIsWritten(*layout, style_plan, styled_column_crosses, default_hidden);
  std::vector<std::uint8_t> p;
  emit_u32(p, row);
  emit_u32(p, style_written ? saved_cell_xf(style_plan, layout->style_xf, merge_format) : 0U);  // iStyleRef
  const bool has_height = layout != nullptr && (layout->has_height || layout->height > 0.0);
  const bool hidden = layout != nullptr ? layout->hidden : default_hidden;
  // A hidden row without its own height also states the sheet default, as Excel writes it.
  const double twips = has_height ? std::round(layout->height * 20.0) : default_twips;
  emit_u16(p, static_cast<std::uint16_t>(std::clamp(twips, 0.0, kMaxRowHeightTwips)));  // miyRw
  std::uint8_t flags1 = 0U;
  if (layout != nullptr && layout->thick_top) {
    flags1 |= kRowThickTop;
  }
  if (layout != nullptr && layout->thick_bottom) {
    flags1 |= kRowThickBottom;
  }
  emit_u8(p, flags1);
  std::uint8_t flags2 = layout == nullptr ? 0U : std::min(layout->outline_level, kMaxOutlineLevel);
  // Every header states visibility, so a row without an override carries the sheet default.
  if (hidden) {
    flags2 |= kRowZeroHeight;
  }
  if (layout != nullptr && layout->collapsed) {
    flags2 |= kRowCollapsed;
  }
  if (layout != nullptr && layout->custom_height) {
    flags2 |= kRowUnsynced;
  }
  if (style_written) {
    flags2 |= kRowGhostDirty;
  }
  emit_u8(p, flags2);
  // fPhShow is a distinct byte, not part of flags2.  It is required even
  // when the phonetic guide is disabled; otherwise ccolspan is misaligned.
  emit_u8(p, layout != nullptr && layout->show_phonetic ? kRowPhoneticShow : 0U);
  emit_u32(p, static_cast<std::uint32_t>(spans.size()));  // ccolspan
  for (const ColSpan& span : spans) {
    emit_u32(p, span.first);  // colMic
    emit_u32(p, span.last);   // colLast
  }
  emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr), p);
}

/// Emits a BrtColInfo per saved column span (`saved_columns`).
void EmitColumnInfos(std::vector<std::uint8_t>& dst, const Sheet& sheet, const CellStyleSavePlan* style_plan,
                     double unsized_width) {
  const std::vector<SavedColumn> columns = saved_columns(sheet, style_plan);
  if (columns.empty()) {
    return;
  }
  emit_empty_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginColInfos));
  std::vector<std::uint8_t> p;
  for (const SavedColumn& saved : columns) {
    const ColumnLayout& column = saved.layout;
    if (column.first > column.last || column.last >= Sheet::kMaxCols) {
      continue;
    }
    p.clear();
    emit_u32(p, column.first);
    emit_u32(p, column.last);
    // A zero coldx is a zero-width column, so one with no width of its own takes the sheet default.
    const bool has_width = HasExplicitColumnWidth(column);
    const double width256 = std::floor(std::max(0.0, has_width ? column.width : unsized_width) * 256.0);
    emit_u32(p, static_cast<std::uint32_t>(std::clamp(width256, 0.0, kMaxColumnWidth256)));
    // BrtColInfo has no style-presence bit; ixfe is mandatory. OOXML spans
    // without a style therefore canonicalize to style 0 on an XLSB reload.
    std::uint32_t ixfe = column.has_style ? saved_cell_xf(style_plan, column.style_xf) : 0U;
    if (saved.merged_style) {
      ixfe = saved_cell_xf(style_plan, 0U, true);
    }
    emit_u32(p, ixfe);  // ixfe
    std::uint16_t flags = has_width && column.custom_width ? kColUserSet : 0U;
    if (has_width && column.best_fit) {
      flags |= kColBestFit;
    }
    if (column.hidden) {
      flags |= kColHidden;
    }
    flags |= static_cast<std::uint16_t>(std::min(column.outline_level, kMaxOutlineLevel) << kColOutlineShift);
    if (column.collapsed) {
      flags |= kColCollapsed;
    }
    if (column.show_phonetic) {
      flags |= kColPhonetic;
    }
    emit_u16(p, flags);
    emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtColInfo), p);
  }
  emit_empty_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtEndColInfos));
}

/// Emits the mandatory worksheet-view and default-formatting suffix. Omitting
/// these records leaves a technically decodable stream that desktop Excel
/// repairs before opening. The defaults match an Excel-created normal
/// worksheet: visible grid/headings and 100% zoom. The default metrics come
/// from the sheet's modelled `<sheetFormatPr>` values.
Expected<void, Error> EmitWorksheetViewsAndFormatting(std::vector<std::uint8_t>& dst, const SheetView& sheet_view,
                                                      const SheetFormatDefaults& defaults, std::size_t sheet_index) {
  emit_empty_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginWsViews));
  RETURN_IF_ERROR(emit_ws_view(dst, sheet_view, 0U, sheet_index));
  RETURN_IF_ERROR(emit_extra_ws_views(dst, sheet_view, sheet_index));
  emit_empty_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtEndWsViews));

  return emit_ws_fmt_info(dst, defaults, sheet_index);
}

/// Emits BrtWsDim, the `sheet_dimension` box the .xlsx `<dimension>` shares,
/// or A1 (0..0 / 0..0) when there is nothing to cover. BrtWsDim is optional in
/// the grammar, but Excel writes it for every sheet, empty ones included, and
/// uses it to establish the used range before reading the cell table.
void EmitWorksheetDimensions(std::vector<std::uint8_t>& dst, const Sheet& sheet, const CellStyleSavePlan* style_plan) {
  const SheetDimension box = sheet_dimension(sheet, style_plan).value_or(SheetDimension{});
  std::vector<std::uint8_t> payload;
  emit_rfx(payload, MergeRange{box.first_row, box.first_col, box.last_row, box.last_col});
  emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtWsDim), payload);
}

void EmitMerges(std::vector<std::uint8_t>& dst, const Sheet& sheet) {
  if (sheet.merges().empty()) {
    return;
  }
  std::size_t valid_count = 0;
  for (const MergeRange& merge : sheet.merges()) {
    if (in_grid(merge)) {
      ++valid_count;
    }
  }
  if (valid_count == 0U) {
    return;
  }
  std::vector<std::uint8_t> count;
  emit_u32(count, static_cast<std::uint32_t>(valid_count));
  emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginMergeCells), count);
  std::vector<std::uint8_t> payload;
  for (const MergeRange& merge : sheet.merges()) {
    if (!in_grid(merge)) {
      continue;
    }
    payload.clear();
    emit_rfx(payload, merge);
    emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtMergeCell), payload);
  }
  emit_empty_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtEndMergeCells));
}

Expected<void, Error> EmitHyperlinks(std::vector<std::uint8_t>& dst, const Sheet& sheet,
                                     const std::vector<std::string>& relationship_ids,
                                     std::string_view book_directory) {
  for (std::size_t i = 0; i < sheet.hyperlinks().size(); ++i) {
    const Hyperlink& hyperlink = sheet.hyperlinks()[i];
    const std::string_view rid =
        i < relationship_ids.size() ? std::string_view(relationship_ids[i]) : std::string_view{};
    SavedHyperlink saved = saved_hyperlink(hyperlink, book_directory);
    if (saved.display != hyperlink.display) {
      Hyperlink written = hyperlink;
      written.display = std::move(saved.display);
      if (auto s = emit_hyperlink(dst, written, rid); !s) {
        return s;
      }
      continue;
    }
    if (auto s = emit_hyperlink(dst, hyperlink, rid); !s) {
      return s;
    }
  }
  return Expected<void, Error>::Ok();
}

/// Emits the model's phonetic settings, the retained records between the
/// merge and hyperlink blocks (any block the reader could not decode), and
/// the model's conditional formats and validations in grammar order:
/// phonetic info, CF blocks, then the single DVals container. With
/// `dvals_placed` the retained container already holds the validations.
Expected<void, Error> EmitFormattingAndValidation(
    std::vector<std::uint8_t>& body, const Sheet& sheet, const std::vector<cf::ConditionalFormat>& cf_formats,
    const std::vector<std::uint8_t>& retained, const FeatureFormulaWriteContext& ctx,
    const std::unordered_set<std::string>& x14_linked, const std::unordered_set<std::string>& x14_payload_ids,
    const std::optional<PhoneticProperties>& absent_phonetic, bool dvals_placed) {
  const auto raw_dvals = static_cast<std::ptrdiff_t>(find_record_offset(retained, kBrtBeginDVals));
  emit_phonetic_info(body, sheet, absent_phonetic);
  body.insert(body.end(), retained.begin(), retained.begin() + raw_dvals);
  for (const CfBlockView& view : cf_saved_layout(cf_formats)) {
    if (auto s = emit_cf_block(body, view, ctx, x14_linked, x14_payload_ids, sheet.name()); !s) {
      return s;
    }
  }
  if (!dvals_placed) {
    // A retained container whose framing the reader could not follow has no slots to fill.
    const bool listed_dvals = std::any_of(
        sheet.validations().begin(), sheet.validations().end(),
        [&](const DataValidation& v) { return !data_validation_in_x14(v, sheet.name(), &ctx.sheet_names); });
    if (raw_dvals != static_cast<std::ptrdiff_t>(retained.size()) && listed_dvals) {
      return make_error(FormulonErrorCode::kIoXlsbRetainedPartStale,
                        "retained XLSB data validations cannot be merged with model validations", kWriteXlsbContext);
    }
    if (auto s = emit_dv_block(body, sheet.validations(), ctx, sheet.name(), sheet.validations_extra_attrs()); !s) {
      return s;
    }
  }
  body.insert(body.end(), retained.begin() + raw_dvals, retained.end());
  return Expected<void, Error>::Ok();
}

// Groups of at least this many cells in their `ref` with at least half of them, rounded down, still shared are
// written as one BrtShrFmla, as Excel writes them; other groups are written cell by cell.
constexpr std::uint64_t kSharedRecordRefCells = 6U;

// The BrtShrFmla tokens of each shared group the save writes as one record, keyed by its master's cell key. A group
// whose master does not encode is written cell by cell.
Expected<std::unordered_map<std::uint64_t, EncodedFormula>, Error> SharedRecordTokens(
    const Sheet& sheet, const SharedRoles& roles, const std::vector<std::string>& sheet_names,
    const SheetRangeTable& sheet_ranges, const NameTable& name_table, ExcelHost excel_host,
    const NameShapes& name_shapes, std::int32_t host_itab) {
  std::unordered_map<std::uint64_t, EncodedFormula> tokens;
  Arena arena;
  for (const SharedRoles::Entry& entry : roles.entries()) {
    const SharedRole& role = entry.role;
    const std::uint64_t ref_cells = (std::uint64_t{role.ref.last_row} - role.ref.first_row + 1U) *
                                    (std::uint64_t{role.ref.last_col} - role.ref.first_col + 1U);
    if (!role.master || ref_cells < kSharedRecordRefCells || role.members < ref_cells / 2U) {
      continue;
    }
    RETURN_IF_ERROR(check_heap());
    const Cell* master = sheet.cell_at(role.master_row, role.master_col);
    arena.reset();
    const parser::AstNode* root = formula_root_for_save(*master, arena);
    if (root == nullptr || unshared_reference(*root, SharedGroupSite::kXlsbSave)) {
      continue;
    }
    auto encoded = encode_shared_formula(*master, role.master_row, role.master_col, sheet_names, sheet_ranges,
                                         name_table, excel_host, name_shapes, host_itab);
    if (encoded) {
      tokens.emplace(entry.key, std::move(encoded.value()));
    }
  }
  return tokens;
}

// Whether a `controls` child names a member through a relationship of the ActiveX `control` type; form controls
// reference `ctrlProp` parts instead.
bool HoldsActiveXControl(std::string_view xml, const std::vector<UnknownRelationship>& relationships) {
  constexpr std::string_view kIdAttr = ":id=\"";
  constexpr std::string_view kControlType = "/relationships/control";
  for (std::size_t at = xml.find(kIdAttr); at != std::string_view::npos; at = xml.find(kIdAttr, at + 1U)) {
    const std::size_t first = at + kIdAttr.size();
    const std::string_view id = xml.substr(first, xml.find('"', first) - first);
    for (const UnknownRelationship& rel : relationships) {
      if (rel.id == id && rel.type.size() >= kControlType.size() &&
          rel.type.compare(rel.type.size() - kControlType.size(), kControlType.size(), kControlType) == 0) {
        return true;
      }
    }
  }
  return false;
}

}  // namespace

std::size_t unwritten_layout_count(const SheetLayout& layout) {
  std::size_t count = 0;
  for (const RowLayout& row : layout.row_overrides) {
    count += row.outline_level > kMaxOutlineLevel ? 1U : 0U;
    count += std::round(row.height * 20.0) > kMaxRowHeightTwips ? 1U : 0U;
  }
  for (const ColumnLayout& column : layout.columns) {
    count += column.outline_level > kMaxOutlineLevel ? 1U : 0U;
    count += HasExplicitColumnWidth(column) && std::floor(column.width * 256.0) > kMaxColumnWidth256 ? 1U : 0U;
  }
  return count;
}

std::size_t unwritten_worksheet_children(const WorksheetRawExtensions& children,
                                         const std::vector<UnknownRelationship>& relationships) {
  // Converted by the splices and emitters in `emit_sheet`, or not saved by Excel (`sheetCalcPr`, and form controls,
  // which Excel's .xlsb keeps in the VML drawing alone). ActiveX controls have no record here and count.
  static constexpr std::array<std::string_view, 11> kWritten = {
      "sheetCalcPr", "protectedRanges",  "scenarios",   "sortState",     "dataConsolidate", "customSheetViews",
      "phoneticPr",  "customProperties", "cellWatches", "ignoredErrors", "webPublishItems",
  };
  std::size_t lost = 0U;
  for (const WorksheetRawChild& child : children) {
    const std::string_view xml = child.xml;
    const std::string_view name = raw_child_name(child);
    const bool controls =
        name == "controls" || (name == "mc:AlternateContent" && xml.find("<controls") != std::string_view::npos);
    if (controls) {
      lost += HoldsActiveXControl(xml, relationships) ? 1U : 0U;
      continue;
    }
    lost += std::find(kWritten.begin(), kWritten.end(), name) != kWritten.end() ? 0U : 1U;
  }
  return lost;
}

std::size_t unwritten_data_table_flags(const std::vector<DataTable>& tables) {
  return static_cast<std::size_t>(
      std::count_if(tables.begin(), tables.end(), [](const DataTable& table) { return table.always_calc_array; }));
}

std::size_t unwritten_worksheet_extensions(std::string_view ext_lst_xml) {
  // Sparkline groups are emitted from this list; slicer lists go with their slicer parts, counted as `slicers`.
  static constexpr std::array<std::string_view, 3> kWritten = {
      "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}",
      "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}",
      "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}",
  };
  constexpr std::string_view kConditionalFormats = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
  if (ext_lst_xml.empty()) {
    return 0U;
  }
  pugi::xml_document doc;
  if (!doc.load_buffer(ext_lst_xml.data(), ext_lst_xml.size())) {
    return 1U;
  }
  std::size_t lost = 0U;
  for (const pugi::xml_node ext : doc.first_child().children()) {
    if (ext.type() != pugi::node_element || local_name(ext) != "ext") {
      continue;
    }
    const std::string_view uri = ext.attribute("uri").value();
    if (uri == kConditionalFormats) {
      // <x14:conditionalFormattings> / <x14:conditionalFormatting> / <x14:cfRule>.
      for (const pugi::xml_node formats : ext.children()) {
        for (const pugi::xml_node format : formats.children()) {
          for (const pugi::xml_node rule : format.children()) {
            lost += local_name(rule) == "cfRule" && rule.attribute("priority") ? 1U : 0U;
          }
        }
      }
      continue;
    }
    lost += std::find(kWritten.begin(), kWritten.end(), uri) != kWritten.end() ? 0U : 1U;
  }
  return lost;
}

std::vector<std::string> hyperlink_relationship_ids(const Sheet& sheet) {
  std::unordered_set<std::string> used;
  std::unordered_map<std::string, std::string> assigned_targets;
  used.reserve(sheet.unknown_relationships().size() + sheet.hyperlinks().size());
  assigned_targets.reserve(sheet.hyperlinks().size());
  for (const UnknownRelationship& relationship : sheet.unknown_relationships()) {
    if (!relationship.id.empty()) {
      used.insert(relationship.id);
    }
  }
  std::size_t next_id = 1U;
  std::vector<std::string> ids;
  ids.reserve(sheet.hyperlinks().size());
  auto fresh_id = [&]() {
    std::string id;
    do {
      id = "rId" + std::to_string(next_id++);
    } while (used.count(id) != 0U);
    used.insert(id);
    return id;
  };
  for (const Hyperlink& hyperlink : sheet.hyperlinks()) {
    if (hyperlink.target.empty()) {
      ids.emplace_back();
      continue;
    }
    if (!hyperlink.rid.empty()) {
      const auto assigned = assigned_targets.find(hyperlink.rid);
      if (assigned != assigned_targets.end() && assigned->second == hyperlink.target) {
        // Multiple BrtHLink records may legitimately share one relationship
        // when they point at the same external target. Preserve that source
        // sharing instead of minting a semantically equivalent duplicate.
        ids.push_back(hyperlink.rid);
        continue;
      }
      if (used.count(hyperlink.rid) == 0U) {
        ids.push_back(hyperlink.rid);
        used.insert(hyperlink.rid);
        assigned_targets.emplace(hyperlink.rid, hyperlink.target);
        continue;
      }
    }
    const std::string fresh = fresh_id();
    assigned_targets.emplace(fresh, hyperlink.target);
    ids.push_back(fresh);
  }
  return ids;
}

Expected<std::vector<std::uint8_t>, Error> emit_sheet(
    const Sheet& sheet, HostFunctionRecalc host, ExcelHost excel_host, SharedStrings& sst,
    const std::vector<std::string>& sheet_names, const SheetRangeTable& sheet_ranges, const NameTable& name_table,
    const std::vector<std::string>& hyperlink_ids, double unsized_column_width, double unsized_row_height,
    std::uint32_t* downgraded_formula_count, std::uint32_t dynamic_array_ifmd, const NameShapes& name_shapes,
    const std::vector<std::string>& table_part_rel_ids, std::string_view drawing_rel_id, bool owns_drawing,
    const RichErrorVmMap* rich_error_vm, std::string_view book_directory,
    const std::optional<PhoneticProperties>& absent_phonetic, const CellStyleSavePlan* style_plan,
    std::string_view legacy_drawing_rel_id, const Workbook::SavedRecalcMarks* recalc_marks,
    const std::vector<std::uint8_t>* custom_views, const Theme& theme, bool selected_by_save,
    const std::vector<DifferentialFormat>* dxfs) {
  std::vector<std::uint8_t> body;
  // Every part of the save reads one view of the sheet's conditional formats.
  std::vector<cf::ConditionalFormat> cf_formats =
      dxfs != nullptr ? saved_conditional_formats(sheet, *dxfs) : sheet.conditional_formats();
  const std::int32_t host_itab = resolve_ixti(sheet_names, sheet.name());

  // Frame: BrtBeginSheet | BrtBeginSheetData | ... | BrtEndSheetData |
  // BrtEndSheet.
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginSheet));
  emit_ws_prop(body, sheet, theme);
  EmitWorksheetDimensions(body, sheet, style_plan);
  const auto own_index =
      static_cast<std::size_t>(std::find(sheet_names.begin(), sheet_names.end(), sheet.name()) - sheet_names.begin());
  // BrtWsFmtInfo always carries a row height, so an unset default is written
  // as the height the sheet lays out at.
  SheetFormatDefaults format_defaults = WithDerivedOutlineLevels(sheet.format_defaults(), sheet.layout());
  if (!format_defaults.has_default_row_height) {
    format_defaults.default_row_height = unsized_row_height;
    format_defaults.has_default_row_height = true;
  }
  // A row without its own height states the default, truncated to twips as BrtWsFmtInfo stores it.
  const std::uint16_t default_row_twips = default_row_height_twips(format_defaults);
  SheetView view = sheet.view();
  view.tab_selected = view.tab_selected || selected_by_save;
  RETURN_IF_ERROR(EmitWorksheetViewsAndFormatting(body, view, format_defaults, own_index));
  EmitColumnInfos(body, sheet, style_plan, unsized_column_width);
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginSheetData));

  ASSIGN_OR_RETURN(const SharedRoles shared_roles, CollectSharedRoles(sheet, name_shapes, host));
  ASSIGN_OR_RETURN(const auto shared_tokens, SharedRecordTokens(sheet, shared_roles, sheet_names, sheet_ranges,
                                                                name_table, excel_host, name_shapes, host_itab));

  // Spilled dynamic-array formulas need special treatment: Excel stores
  // every cell of the spill footprint (the anchor and its phantoms) as a
  // PtgExp "shell" cell record, with the real tokens carried once in the
  // anchor's `BrtArrFmla`. Phantom cells are not stored in `Sheet::rows()`
  // (they live in the spill table), so gather them here keyed by their
  // absolute (row, col) before walking rows. Only genuine spills (a
  // footprint larger than one cell) are treated this way; a scalar result
  // stays an ordinary formula cell.
  struct PhantomShell {
    std::uint32_t anchor_row = 0;
    std::uint32_t anchor_col = 0;
    const Value* value = nullptr;  // into the sheet's spill region, or `blank`
    bool calculate_on_open = false;
  };
  const Value blank = Value::blank();
  std::map<std::uint32_t, std::map<std::uint32_t, PhantomShell>> phantoms;
  for (const auto& [anchor_row, cells] : sheet.rows()) {
    for (const auto& [col, cell] : cells) {
      if (cell.formula_text.empty()) {
        continue;
      }
      const SpillRegion* region = sheet.spill_region_at_anchor(anchor_row, col);
      if (region == nullptr || static_cast<std::uint64_t>(region->rows) * region->cols <= 1U) {
        continue;
      }
      RETURN_IF_ERROR(check_heap({std::uint64_t{region->rows} * region->cols * kSpilledCellBytes}));
      // A spilled cell is marked as its anchor's cell record is.
      const bool calculate_on_open = formula_cell_recalc_flags(sheet, anchor_row, col, cell, name_shapes, host,
                                                               recalc_mark_at(recalc_marks, anchor_row, col))
                                         .calculate_on_open;
      for (std::uint32_t r = 0; r < region->rows; ++r) {
        for (std::uint32_t c = 0; c < region->cols; ++c) {
          if (r == 0 && c == 0) {
            continue;  // anchor: emitted as an anchor record, not a phantom
          }
          const std::size_t idx = static_cast<std::size_t>(r) * region->cols + c;
          const Value* value = idx < region->cells.size() ? &region->cells[idx] : &blank;
          phantoms[anchor_row + r][col + c] = PhantomShell{anchor_row, col, value, calculate_on_open};
        }
      }
    }
  }

  // Walk rows in ascending order. The Sheet's row map is unordered, so we
  // collect indices first (union of stored rows and phantom-only rows) and
  // sweep them with the rows of every merge whose members are written.
  std::vector<std::uint32_t> row_indices;
  row_indices.reserve(sheet.rows().size() + phantoms.size() + sheet.layout().row_overrides.size());
  for (const auto& kv : sheet.rows()) {
    row_indices.push_back(kv.first);
  }
  for (const auto& kv : phantoms) {
    row_indices.push_back(kv.first);
  }
  for (const RowLayout& layout : sheet.layout().row_overrides) {
    if (layout.row < Sheet::kMaxRows) {
      row_indices.push_back(layout.row);
    }
  }
  // The rows a whole-row merge formats are written too.
  const std::vector<std::pair<std::uint32_t, std::uint32_t>> format_rows = merge_format_rows(sheet, style_plan);
  std::vector<std::pair<std::uint32_t, std::uint32_t>> row_intervals = written_merge_rows(sheet);
  row_intervals.insert(row_intervals.end(), format_rows.begin(), format_rows.end());
  SavedRowSweep saved_rows(std::move(row_indices), std::move(row_intervals));

  std::unordered_set<std::uint64_t> downgraded_array_anchors;

  // A row header's spans cover its 16-row block: every column the block's rows emit, and the anchor column of each
  // note and thread in the block, as Excel saves them. Only emitted cells count, never empty slots. Plans and spans
  // are built one block at a time, just before the block's rows are written.
  constexpr std::uint32_t kSpanBlockRows = 16U;
  std::unordered_map<std::uint32_t, std::vector<std::uint32_t>> anchor_cols_by_block;
  for (const CellComment& note : sheet.comments()) {
    anchor_cols_by_block[note.row / kSpanBlockRows].push_back(note.col);
  }
  for (const ThreadedComment& thread : sheet.threaded_comments()) {
    anchor_cols_by_block[thread.row / kSpanBlockRows].push_back(thread.col);
  }
  static const RowCells kNoCells;
  // The rows of the current 16-row block, read one row ahead of the sweep, and their plans.
  std::vector<std::uint32_t> block_rows;
  std::optional<std::uint32_t> next_row = saved_rows.next();
  std::vector<RowEmitPlan> block_plans;
  std::vector<ColSpan> spans;
  // Cells inside a merged range take the plan's merged entries; every member of one not spanning a whole axis is
  // written. The block pass reads ahead of the row loop, so each keeps its own index to query rows in ascending order.
  MergedCellIndex block_merged_cells(sheet.merges());
  MergedCellIndex merged_cells(sheet.merges());
  const auto start_block = [&]() {
    const std::uint32_t block = *next_row / kSpanBlockRows;
    block_rows.clear();
    while (next_row && *next_row / kSpanBlockRows == block) {
      block_rows.push_back(*next_row);
      next_row = saved_rows.next();
    }
    block_plans.assign(block_rows.size(), RowEmitPlan());
    spans.clear();
    for (std::size_t i = 0; i < block_rows.size(); ++i) {
      const std::uint32_t row = block_rows[i];
      const auto stored_it = sheet.rows().find(row);
      const auto phantom_it = phantoms.find(row);
      RowEmitPlan& plan = block_plans[i];
      plan = row_emit_plan(sheet, row, stored_it != sheet.rows().end() ? stored_it->second : kNoCells,
                           phantom_it != phantoms.end(), style_plan,
                           block_merged_cells.empty() ? nullptr : &block_merged_cells.spans(row),
                           block_merged_cells.empty() ? nullptr : &block_merged_cells.member_spans(row));
      if (stored_it != sheet.rows().end()) {
        for (const auto& [col, cell] : stored_it->second) {
          if (!IsEmptySlot(sheet, row, col, cell, style_plan, block_merged_cells)) {
            AddColToSpans(spans, col);
          }
        }
      }
      for (const EmittedRun& piece : plan.runs) {
        AddPieceToSpans(piece.first, piece.end, [&spans](std::uint32_t col) { AddColToSpans(spans, col); });
      }
      if (phantom_it != phantoms.end()) {
        for (const auto& entry : phantom_it->second) {
          AddColToSpans(spans, entry.first);
        }
      }
    }
    const auto anchors_it = anchor_cols_by_block.find(block);
    if (anchors_it != anchor_cols_by_block.end()) {
      for (const std::uint32_t col : anchors_it->second) {
        AddColToSpans(spans, col);
      }
    }
  };

  std::vector<std::uint8_t> cell_payload;
  const bool zero_height = sheet.format_defaults().zero_height;
  const bool styled_column_crosses = StyledColumnCrossesEveryRow(sheet.layout(), style_plan);
  // Writes the `BrtValueMeta` of an error cell saved with a rich value, ahead of its cell record.
  const auto emit_value_meta = [&](std::uint32_t row, std::uint32_t col, const Value& shown) {
    if (rich_error_vm == nullptr || !stored_cell_value(shown).is_error()) {
      return;
    }
    const std::uint32_t vm = rich_error_vm_at(*rich_error_vm, row, col);
    if (vm == 0U) {
      return;
    }
    cell_payload.clear();
    emit_u32(cell_payload, vm);
    emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtValueMeta), cell_payload);
  };
  std::size_t block_at = 0;
  while (block_at < block_rows.size() || next_row) {
    if (block_at == block_rows.size()) {
      start_block();
      block_at = 0;
    }
    const std::size_t row_at = block_at++;
    const std::uint32_t row = block_rows[row_at];
    const RowLayout* row_layout = find_row_override(sheet.layout(), row);
    const auto stored_it = sheet.rows().find(row);
    const RowCells* row_cells = stored_it != sheet.rows().end() ? &stored_it->second : nullptr;
    const auto phantom_it = phantoms.find(row);
    const std::map<std::uint32_t, PhantomShell>* row_phantoms =
        phantom_it != phantoms.end() ? &phantom_it->second : nullptr;
    RETURN_IF_ERROR(check_room_to_append(body));
    RETURN_IF_ERROR(sst.check_room_for((row_cells != nullptr ? row_cells->stored_count() : 0U) +
                                       (row_phantoms != nullptr ? row_phantoms->size() : 0U)));

    // Blank formatted columns, written as `BrtCellBlank` records, or the
    // row's explicit defaults written as its own xf-0 row format.
    const RowEmitPlan& plan = block_plans[row_at];
    const std::vector<EmittedRun>& runs = plan.runs;
    // A row a whole-row merge formats takes the merged entry of xf 0 as its row format.
    const bool merge_format = row_takes_merge_format(format_rows, row_layout, row, style_plan);
    RowLayout converted;
    if (plan.as_row_format || merge_format) {
      if (row_layout != nullptr) {
        converted = *row_layout;
      }
      converted.row = row;
      converted.has_style = true;
      converted.style_xf = 0U;
      row_layout = &converted;
    }

    // A row with nothing to emit is skipped so we do not emit
    // a bare BrtRowHdr.
    bool any = !runs.empty();
    if (row_cells != nullptr && !any) {
      for (const auto& [col, cell] : *row_cells) {
        if (!IsEmptySlot(sheet, row, col, cell, style_plan, merged_cells)) {
          any = true;
          break;
        }
      }
    }
    if (row_phantoms != nullptr) {
      any = any || !row_phantoms->empty();
    }
    if (!any && (row_layout == nullptr ||
                 !RowWrittenWithoutCells(*row_layout, style_plan, styled_column_crosses, zero_height))) {
      continue;
    }

    EmitRowHeader(body, row, row_layout, zero_height, default_row_twips, spans, style_plan, styled_column_crosses,
                  merge_format);
    // Ascending three-way merge of stored entries, phantoms and run columns; a
    // column in both a stored entry and a phantom takes the entry path unless
    // it is style-only, a phantom wins over a run column, and a stored entry
    // and a run never share a column.
    RowCells::const_iterator entry_it = row_cells != nullptr ? row_cells->begin() : RowCells::const_iterator();
    const RowCells::const_iterator entry_end = row_cells != nullptr ? row_cells->end() : RowCells::const_iterator();
    auto ph = row_phantoms != nullptr ? row_phantoms->begin() : std::map<std::uint32_t, PhantomShell>::const_iterator();
    const auto ph_end =
        row_phantoms != nullptr ? row_phantoms->end() : std::map<std::uint32_t, PhantomShell>::const_iterator();
    auto run = runs.begin();
    std::uint64_t run_col = run != runs.end() ? run->first : UINT64_MAX;
    const auto advance_run_past = [&](std::uint64_t col) {
      while (run != runs.end() && run_col <= col) {
        run_col = col + 1U;
        if (run_col >= run->end) {
          ++run;
          run_col = run != runs.end() ? run->first : UINT64_MAX;
        }
      }
    };
    while (entry_it != entry_end || ph != ph_end || run != runs.end()) {
      const std::uint32_t entry_col = entry_it != entry_end ? (*entry_it).col : UINT32_MAX;
      const std::uint32_t phantom_col = ph != ph_end ? ph->first : UINT32_MAX;
      if (run_col < entry_col && run_col < phantom_col) {
        const std::uint64_t stop = std::min<std::uint64_t>({run->end, entry_col, phantom_col});
        for (std::uint64_t run_at = run_col; run_at < stop; ++run_at) {
          const auto at = static_cast<std::uint32_t>(run_at);
          emit_blank(body, cell_payload, at, saved_cell_xf(style_plan, run->xf, merged_cells.covers(row, at)));
        }
        advance_run_past(stop - 1U);
        continue;
      }
      const std::uint32_t col = std::min(entry_col, phantom_col);
      advance_run_past(col);
      const Cell* cell = nullptr;
      if (entry_col == col) {
        cell = &(*entry_it).cell;
        ++entry_it;
      }
      const bool phantom = phantom_col == col;
      const auto cur_ph = ph;
      if (phantom) {
        ++ph;
      }
      // A spilled cell carrying only its own style is still the spill's.
      if (cell != nullptr && !IsEmptySlot(sheet, row, col, *cell, style_plan, merged_cells) &&
          !(phantom && cell->formula_text.empty())) {
        const std::uint32_t xf = saved_cell_xf(style_plan, cell->xf_index, merged_cells.covers(row, col));
        const CellRecalcFlags recalc = formula_cell_recalc_flags(sheet, row, col, *cell, name_shapes, host,
                                                                 recalc_mark_at(recalc_marks, row, col));
        const SpillRegion* region = cell->formula_text.empty() ? nullptr : sheet.spill_region_at_anchor(row, col);
        // A dynamic-array formula keeps that form (its `BrtCellMeta` naming
        // the XLDAPR entry) even when it does not spill; a legacy CSE block
        // keeps the array form alone, over its own extent.
        const bool dynamic = dynamic_array_ifmd != 0U && is_dynamic_array_formula(*cell);
        const bool cse = cell->array_block_rows != 0U;
        if (region != nullptr || dynamic || cse) {
          const std::uint32_t rows = cse ? cell->array_block_rows : region != nullptr ? region->rows : 1U;
          const std::uint32_t cols = cse ? cell->array_block_cols : region != nullptr ? region->cols : 1U;
          const std::uint32_t last_row = row + rows - 1U;
          const std::uint32_t last_col = col + cols - 1U;
          const Value& anchor_value =
              region != nullptr && !region->cells.empty() ? region->cells.front() : cell->cached_value;
          bool downgraded_to_literal = false;
          const std::size_t meta_at = body.size();
          emit_value_meta(row, col, anchor_value);
          RETURN_IF_ERROR(emit_array_anchor(body, cell_payload, *cell, anchor_value, recalc.always_calculates,
                                            recalc.calculate_on_open, col, xf, row, last_row, last_col, sheet_names,
                                            sheet_ranges, name_table, excel_host, sst, downgraded_formula_count,
                                            &downgraded_to_literal, name_shapes, host_itab));
          if (downgraded_to_literal) {
            downgraded_array_anchors.insert(dynamic_array_cell_key(row, col));
          } else if (dynamic) {
            // The `BrtCellMeta` naming the XLDAPR entry goes ahead of the anchor once it is known to stay a
            // formula; ahead of a literal it would mark the next formula record instead.
            std::vector<std::uint8_t> meta;
            cell_payload.clear();
            emit_u32(cell_payload, dynamic_array_ifmd);
            emit_record(meta, static_cast<std::uint16_t>(XlsbRecordType::BrtCellMeta), cell_payload);
            body.insert(body.begin() + static_cast<std::ptrdiff_t>(meta_at), meta.begin(), meta.end());
          }
        } else if (const DataTable* table = sheet.data_table_anchored_at(row, col);
                   table != nullptr && cell->formula_text.empty()) {
          emit_data_table_anchor(body, cell_payload, *cell, col, xf, *table, sst);
        } else if (const SharedRole* shared = shared_roles.find(row, col);
                   shared != nullptr &&
                   shared_tokens.count(dynamic_array_cell_key(shared->master_row, shared->master_col)) != 0U) {
          emit_value_meta(row, col, cell->cached_value);
          emit_shared_formula_cell(body, cell_payload, *cell, col, xf, recalc.calculate_on_open, shared->master_row,
                                   shared->master_col, shared->ref,
                                   shared->master ? &shared_tokens.at(dynamic_array_cell_key(row, col)) : nullptr);
        } else {
          emit_value_meta(row, col, cell->cached_value);
          RETURN_IF_ERROR(emit_cell(body, cell_payload, *cell, row, col, xf, recalc.calculate_on_open, sst, sheet_names,
                                    sheet_ranges, name_table, excel_host, downgraded_formula_count, name_shapes,
                                    host_itab));
        }
        continue;
      }
      if (phantom) {
        if (downgraded_array_anchors.count(
                dynamic_array_cell_key(cur_ph->second.anchor_row, cur_ph->second.anchor_col)) != 0U) {
          continue;
        }
        const std::uint32_t xf_index = saved_cell_xf(style_plan, select_effective_xf(sheet, row, col).xf_index);
        emit_value_meta(row, col, *cur_ph->second.value);
        emit_array_phantom(body, cell_payload, col, xf_index, *cur_ph->second.value, cur_ph->second.anchor_row,
                           cur_ph->second.anchor_col, cur_ph->second.calculate_on_open);
      }
    }
  }

  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheetData));
  // Retained tail records bracket the merged-cell block so a sheet read from
  // an .xlsb keeps its conditional formatting, data validation, hyperlinks,
  // auto-filter and print setup in their original stream positions. The
  // buffers hold already-framed records, so this is a byte append.
  // The x14 data-bar rules follow the model: retained ones are brought in
  // line with it, missing ones are added.
  XlsbSheetTail tail = sheet.xlsb_tail();
  // Print options and margins come from the model ahead of the FRT splices below.
  splice_print_records(tail.after_hyperlinks, sheet.print_settings());
  splice_custom_properties(tail.after_hyperlinks, sheet.raw_extensions());
  splice_cell_watches(tail.after_hyperlinks, sheet.raw_extensions());
  splice_ignored_errors(tail.after_hyperlinks, sheet.raw_extensions());
  splice_web_publish_items(tail.after_hyperlinks, sheet.raw_extensions());
  splice_scenarios(tail.before_merges, sheet.raw_extensions());
  splice_auto_filter(tail.before_merges, sheet);
  splice_data_consolidate(tail.before_merges, sheet.raw_extensions());
  if (custom_views != nullptr) {
    tail.before_merges.insert(tail.before_merges.end(), custom_views->begin(), custom_views->end());
  }
  const FeatureFormulaWriteContext frt_ctx{sheet_names, sheet_ranges, name_table, excel_host};
  std::unordered_set<std::string> retained14_ids;
  for (const std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    collect_x14_rule_ids(*slot, retained14_ids);
  }
  assign_x14_link_ids(cf_formats, own_index, retained14_ids);
  std::unordered_set<std::string> x14_linked;
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    RETURN_IF_ERROR(reconcile_x14_data_bars(*slot, cf_formats, x14_linked, sheet.name(), frt_ctx, tail.extern_sheets));
  }
  RETURN_IF_ERROR(add_x14_data_bars(tail.after_hyperlinks, cf_formats, x14_linked, sheet.name(), frt_ctx));
  // Standalone x14 CF rules (visual rules with a custom icon set or a threshold naming another sheet, formula rules
  // naming another sheet) and sparkline groups are model-owned future records; retained rules are
  // rewritten in place, missing ones are added.
  std::unordered_set<const cf::CFRule*> rules14_linked;
  for (std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    RETURN_IF_ERROR(reconcile_x14_rules(*slot, cf_formats, frt_ctx, sheet.name(), tail.extern_sheets, rules14_linked));
  }
  retained14_ids.clear();
  for (const std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    collect_x14_rule_ids(*slot, retained14_ids);
  }
  RETURN_IF_ERROR(add_x14_rules(tail.after_hyperlinks, cf_formats, frt_ctx, sheet.name(), own_index, rules14_linked,
                                retained14_ids));
  // A retained BrtBeginDVals container (one holding records outside the model) takes the main validations in place.
  ASSIGN_OR_RETURN(const bool dvals_placed, place_listed_validations(tail.after_merges_before_hyperlinks,
                                                                     tail.extern_sheets, sheet.validations(), frt_ctx,
                                                                     sheet.name(), sheet.validations_extra_attrs()));
  // Validations naming another sheet are model-owned BrtDVal14 records,
  // rewritten in place like the x14 CF rules.
  RETURN_IF_ERROR(place_x14_validations(tail, sheet.validations(), frt_ctx, sheet.name(),
                                        sheet.validations_extra_attrs(), dvals_placed));
  RETURN_IF_ERROR(add_sparkline_groups(tail.after_hyperlinks, sheet.ext_lst_xml(), frt_ctx, sheet.name(), own_index));
  // A model-owned drawing replaces any retained BrtDrawing record.
  if (owns_drawing) {
    strip_drawing_records(tail.after_hyperlinks);
  }
  if (!drawing_rel_id.empty()) {
    splice_drawing(tail.after_hyperlinks, drawing_rel_id);
  }
  if (!legacy_drawing_rel_id.empty()) {
    strip_drawing_records(tail.after_hyperlinks, kBrtLegacyDrawing);
    splice_legacy_drawing(tail.after_hyperlinks, legacy_drawing_rel_id);
  }
  // Table parts are model-owned; their BrtListPart records join the tail.
  splice_list_parts(tail.after_hyperlinks, table_part_rel_ids);
  const std::vector<ProtectedRange> protected_ranges = read_protected_ranges(sheet.raw_extensions());
  RETURN_IF_ERROR(add_range_protections14(tail.after_hyperlinks, protected_ranges, own_index));
  // Sheet and range protection, conditional formatting and data validation
  // are emitted from the model. Protection leads the tail: the one record the grammar
  // puts ahead of it (BrtSheetCalcProp) is one Excel does not persist.
  RETURN_IF_ERROR(emit_sheet_protection(body, sheet.protection()));
  RETURN_IF_ERROR(emit_range_protections(body, protected_ranges, own_index));
  body.insert(body.end(), tail.before_merges.begin(), tail.before_merges.end());
  EmitMerges(body, sheet);
  std::unordered_set<std::string> x14_payload_ids;
  for (const std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    collect_x14_rule_ids(*slot, x14_payload_ids);
  }
  RETURN_IF_ERROR(EmitFormattingAndValidation(body, sheet, cf_formats, tail.after_merges_before_hyperlinks, frt_ctx,
                                              x14_linked, x14_payload_ids, absent_phonetic, dvals_placed));
  RETURN_IF_ERROR(EmitHyperlinks(body, sheet, hyperlink_ids, book_directory));
  body.insert(body.end(), tail.after_hyperlinks.begin(), tail.after_hyperlinks.end());
  emit_sheet_uid(body, sheet, own_index);
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheet));
  return body;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
