#include "io/xlsb/sheet_reader.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/array_anchor_budget.h"
#include "io/package_reader_common.h"
#include "io/protection_xml.h"
#include "io/rich_value_errors.h"
#include "io/rich_values.h"
#include "io/sheet_phonetic.h"
#include "io/sheet_reader.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/cell_watch_records.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/dv_records.h"
#include "io/xlsb/feature_formula.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/hyperlink_records.h"
#include "io/xlsb/ignored_error_records.h"
#include "io/xlsb/print_records.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/scenario_records.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xlsb/sheet_reader_internal.h"
#include "io/xlsb/sheet_record_flags.h"
#include "io/xlsb/sparkline_records.h"
#include "io/xlsb/view_records.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "phonetic.h"
#include "sheet.h"
#include "sheet_layout_edit.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using detail::CellHeaderInfo;
using detail::ChargeLoad;
using detail::CommitCell;
using detail::DecodeFormulaText;
using detail::DecodeLiteralCell;
using detail::DecodeStoredNumber;
using detail::ReadCellHeader;
using detail::ReadCellParsedFormula;
using detail::RecordDisposition;
using detail::ResolveUnmodelledRecord;
using detail::RetainTailRecord;

/// Decodes a `BrtTable` payload ([MS-XLSB] 2.4.846, record 428): RfX, rwInput1 /
/// colInput1, rwInput2 / colInput2 (u32 each), then fRw, fTbl2, fDeleted1,
/// fDeleted2, fAlwaysCalc in the low bits of one byte. An input the flags
/// say to ignore is not validated. False when the record is short or names
/// cells off the grid.
bool DecodeDataTableRecord(ByteSpan p, DataTable* out) {
  auto rfx = read_rfx(p);
  if (!rfx) {
    return false;
  }
  std::uint32_t cells[4] = {};
  for (std::uint32_t& cell : cells) {
    auto v = read_u32(p);
    if (!v) {
      return false;
    }
    cell = v.value();
  }
  auto flags = read_u8(p);
  if (!flags) {
    return false;
  }
  // A table in the first row or column, which an .xlsx can state, is kept as read; it does not evaluate.
  const MergeRange ref = rfx.value();
  if (ref.last_row < ref.first_row || ref.last_col < ref.first_col ||
      !Sheet::coord_in_grid(ref.last_row, ref.last_col)) {
    return false;
  }
  DataTable table;
  table.ref = ref;
  table.row_oriented = (flags.value() & kTableRowInput) != 0U;
  table.two_dimensional = (flags.value() & kTableTwoDimensional) != 0U;
  table.always_calc = (flags.value() & kTableAlwaysCalc) != 0U;
  const auto input = [&](bool present, bool deleted, std::uint32_t row, std::uint32_t col, DataTableInput* in) {
    in->present = present;
    in->deleted = present && deleted;
    if (!present || in->deleted) {
      return true;
    }
    in->row = row;
    in->col = col;
    return Sheet::coord_in_grid(row, col);
  };
  if (!input(true, (flags.value() & kTableDeletedInput1) != 0U, cells[0], cells[1], &table.r1) ||
      !input(table.two_dimensional, (flags.value() & kTableDeletedInput2) != 0U, cells[2], cells[3], &table.r2)) {
    return false;
  }
  // Spelled out on an xlsx save, as for a table built here; `aca` has no XLSB bit.
  table.explicit_attrs = kDataTableExplicitDt2D | kDataTableExplicitDtr | kDataTableExplicitDel1 |
                         kDataTableExplicitDel2 | kDataTableExplicitCa;
  *out = table;
  return true;
}

/// Decodes the model-owned tail features -- sheet and range protection, the AutoFilter,
/// the phonetic settings, conditional formatting blocks, the data-validation
/// container and the sheet's closing revision uid -- which the writer
/// re-emits from `Sheet`. `rec` has just been read from `cursor`; a block's
/// remaining records are consumed here. A record or block holding content
/// outside the supported set is retained verbatim instead. Returns false
/// for any other record.
Expected<bool, Error> DecodeTailFeature(ByteSpan& cursor, const std::uint8_t* framed, const XlsbRecord& rec,
                                        SheetDecodeState& state, Sheet& sheet, const FeatureFormulaReadContext& ctx) {
  const auto type = static_cast<XlsbRecordType>(rec.type);
  if (rec.type == kBrtSheetProtection || rec.type == kBrtSheetProtectionIso) {
    SheetProtection& protection = sheet.mutable_protection();
    const bool ok = rec.type == kBrtSheetProtection ? decode_sheet_protection(rec.payload, protection)
                                                    : decode_sheet_protection_iso(rec.payload, protection);
    if (!ok) {
      StructuredLog("xlsb.protection.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBrtRangeProtection || rec.type == kBrtRangeProtectionIso) {
    // An Iso record is decoded together with the BrtRangeProtection after it.
    ByteSpan iso{};
    ByteSpan payload = rec.payload;
    bool paired = rec.type == kBrtRangeProtection;
    if (!paired) {
      ByteSpan peek = cursor;
      auto next = read_record(peek);
      if (next && next.value().type == kBrtRangeProtection) {
        iso = rec.payload;
        payload = next.value().payload;
        cursor = peek;
        paired = true;
      }
    }
    ProtectedRange range;
    const RangeProtectionRead read =
        paired ? decode_range_protection(payload, iso, range) : RangeProtectionRead::kUndecodable;
    if (read == RangeProtectionRead::kDecoded) {
      state.protected_ranges.push_back(std::move(range));
    } else if (read == RangeProtectionRead::kSecurityDescriptor) {
      // The binary descriptor has no model field; the records go back out as read.
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    } else {
      ++state.skipped_features;
      StructuredLog("xlsb.reader.skipped")
          .field("kind", std::string_view("protected_range"))
          .field("sheet", static_cast<std::int64_t>(ctx.sheet_index))
          .warn();
    }
    return true;
  }
  if (rec.type == kBrtBeginScenMan) {
    // A block that decodes whole becomes the `<scenarios>` child; any other is kept as read.
    std::vector<XlsbRecord> records{rec};
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndScenMan) {
        break;
      }
      records.push_back(next);
    }
    std::optional<std::string> xml = decode_scenarios(records);
    if (xml) {
      state.scenarios = std::move(*xml);
    } else {
      StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBrtBeginCellWatches) {
    // A block whose every record decodes becomes the `<cellWatches>` child; any other is kept as read.
    std::vector<std::string> refs;
    bool decoded = true;
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndCellWatches) {
        break;
      }
      std::optional<std::string> ref;
      if (next.type == kBrtCellWatch) {
        ref = decode_cell_watch(next.payload);
      }
      if (ref) {
        refs.push_back(std::move(*ref));
      } else {
        decoded = false;
      }
    }
    if (decoded) {
      state.cell_watches.insert(state.cell_watches.end(), refs.begin(), refs.end());
    } else {
      StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBrtBeginCellIgnoreECs) {
    // A block whose every record decodes becomes the `<ignoredErrors>` child; any other is kept as read.
    std::vector<std::string> elements;
    bool decoded = true;
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndCellIgnoreECs) {
        break;
      }
      std::optional<std::string> element;
      if (next.type == kBrtCellIgnoreEC) {
        element = decode_ignored_error(next.payload);
      }
      if (element) {
        elements.push_back(std::move(*element));
      } else {
        decoded = false;
      }
    }
    if (decoded) {
      state.ignored_errors.insert(state.ignored_errors.end(), elements.begin(), elements.end());
    } else {
      StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    return true;
  }
  if (rec.type == kBeginAFilter) {
    ByteSpan after = cursor;
    auto filter = read_auto_filter_block(after, rec.payload);
    std::vector<std::uint8_t> rewritten;
    if (filter && emit_auto_filter_block(rewritten, filter.value()) == 0U) {
      sheet.set_auto_filter(std::move(filter.value()));
      cursor = after;
      return true;
    }
    // A block the model would not write back whole is kept, through its BrtEndAFilter.
    for (;;) {
      ASSIGN_OR_RETURN(auto next, read_record(cursor));
      if (next.type == kBrtEndAFilter) {
        break;
      }
    }
    StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
    RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    return true;
  }
  if (rec.type == kBrtPhoneticInfo) {
    PhoneticProperties props;
    if (decode_phonetic_info(rec.payload, props)) {
      set_sheet_phonetic_properties(sheet, props);
    } else {
      RetainTailRecord(state, type, framed, static_cast<std::size_t>(cursor.data - framed));
    }
    state.merges_seen = true;
    return true;
  }
  if (rec.type == kAcBegin && is_acuid_begin(rec.payload)) {
    // The sheet's own wrapper is the one BrtEndSheet follows.
    ByteSpan after = cursor;
    auto uid = read_record(after);
    auto end = read_record(after);
    ByteSpan peek = after;
    auto next = read_record(peek);
    if (uid && uid.value().type == kUid && uid.value().payload.size == kGuidBytes && end &&
        end.value().type == kAcEnd && next &&
        next.value().type == static_cast<std::uint16_t>(XlsbRecordType::BrtEndSheet)) {
      set_sheet_uid(sheet, uid.value().payload.data);
      cursor = after;
      return true;
    }
  }
  const bool is_cf = rec.type == kBrtBeginConditionalFormatting;
  if (!is_cf && rec.type != kBrtBeginDVals) {
    return false;
  }
  const std::uint16_t end_type = is_cf ? kBrtEndConditionalFormatting : kBrtEndDVals;
  for (;;) {
    ASSIGN_OR_RETURN(auto next, read_record(cursor));
    if (next.type == end_type) {
      break;
    }
  }
  const ByteSpan block{framed, static_cast<std::size_t>(cursor.data - framed)};
  // Both block kinds sit after the merged cells; later records follow them.
  state.merges_seen = true;
  bool decoded = false;
  if (is_cf) {
    if (auto format = decode_cf_block(block, ctx)) {
      sheet.mutable_conditional_formats().push_back(std::move(*format));
      decoded = true;
    }
  } else if (std::string attrs; auto validations = decode_dv_block(block, ctx, &attrs)) {
    if (sheet.validations_extra_attrs().empty()) {
      sheet.set_validations_extra_attrs(std::move(attrs));
    }
    std::vector<DataValidation>& dst = sheet.mutable_validations();
    dst.insert(dst.end(), std::make_move_iterator(validations->begin()), std::make_move_iterator(validations->end()));
    decoded = true;
  }
  if (!decoded) {
    StructuredLog("xlsb.feature.retained_raw").field("record_type", static_cast<std::int64_t>(rec.type)).warn();
    RetainTailRecord(state, type, block.data, block.size);
  }
  return true;
}

/// Registers each recorded dynamic-array anchor as a spill region so the
/// footprint's non-anchor cells' raw literal payload (Excel writes a
/// plain `BrtCellRk` / `BrtCellReal` / ... for the cached spill targets
/// of e.g. `=SEQUENCE(3)` in F6, spilling into F7:F8) does not read back
/// as independent literals that block the anchor's own re-spill on
/// recalc. Shares `register_array_spills` with the OOXML reader. Must
/// run only after the entire sheet has
/// been decoded -- see the `BrtArrFmla` case's comment in
/// `DecodeSheetBin` for why registering inline (while later rows in the
/// footprint have not been decoded yet) does not work.
Expected<void, Error> RegisterArraySpills(Workbook& wb, std::size_t sheet_index,
                                          const std::vector<ArrayAnchor>& anchors) {
  return register_array_spills(wb.sheet(sheet_index), anchors, FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb_reader",
                               "xlsb");
}

/// Materialises row visibility after all worksheet records have been read.
///
/// A complete BrtRowHdr is an explicit visible-row record when BrtWsFmtInfo's
/// fDyZero says rows are hidden by default. When that default is clear, a
/// header with no row flags is only the structural prefix for its cells and
/// must not become a model override. Deferring this decision also handles
/// producers that place BrtWsFmtInfo after the row stream. For duplicate row
/// headers, the first effective header wins, matching insert_row_override's
/// reader contract; a structural header only wins when the sheet default
/// makes its visibility explicit.
void ApplyDecodedRowHeaders(Sheet& sheet, const std::vector<SheetDecodeState::DecodedRowHeader>& headers) {
  const bool default_hidden = sheet.format_defaults().zero_height;
  const std::uint16_t default_twips = default_row_height_twips(sheet.format_defaults());
  std::unordered_set<std::uint32_t> seen_rows;
  seen_rows.reserve(headers.size());
  for (const SheetDecodeState::DecodedRowHeader& header : headers) {
    RowLayout layout = header.layout;
    bool has_override = header.has_override;
    // A synced height other than 0 and the sheet default is an automatic height, as `ht` without `customHeight`.
    // Unlike an xlsx `ht`, one at the default is dropped: Excel states miyRw on every row.
    const std::uint16_t synced = header.synced_height_twips;
    if (synced != 0U && synced != default_twips) {
      layout.height = static_cast<double>(synced) / 20.0;
      layout.has_height = true;
      has_override = true;
    }
    if (!has_override && !default_hidden) {
      continue;
    }
    if (!seen_rows.insert(layout.row).second) {
      continue;
    }
    if (has_override) {
      insert_row_override(sheet.mutable_layout(), layout);
      continue;
    }
    RowLayout visible;
    visible.row = layout.row;
    insert_row_override(sheet.mutable_layout(), visible);
  }
}

/// Workbook-level tables a worksheet record decodes against.
struct SheetDecodeInputs {
  const SharedStringTable& sst;
  std::deque<std::string>& text_storage;
  const std::vector<std::string>& sheet_names;
  const std::vector<XlsbName>& name_table;
  // `local_name_positions(name_table, sheet_index)`, shared by the sheet's formulas.
  const std::vector<std::size_t>& host_local_names;
  const std::vector<XlsbSheetRange>& sheet_ranges;
  const XlsbExternalBooks& external_books;
  std::uint32_t* undecoded_formula_count;
};

/// Gives each `PtgExp` cell the formula of the `BrtShrFmla` whose range covers it and starts on the row the
/// `PtgExp` names, decoded at the cell. A cell inside an array formula's range is that formula's (its
/// `BrtArrFmla` already set it); a cell no shared record covers keeps its cached value and no formula. A record that
/// gives any cell its formula becomes one of the sheet's shared-formula groups over its range, those cells its
/// members, as a loaded `.xlsx` group does.
Expected<void, Error> ResolveSharedFormulas(Workbook& wb, std::size_t sheet_index, const SheetDecodeState& state,
                                            const SheetDecodeInputs& in) {
  // A PtgExp names its owner's master: owners are kept per master row, ordered by master column. A cell's owner is
  // the one whose master is the named cell, or, when the PtgExp names no column, the last one there whose master
  // is at or left of the cell; either way its range must cover the cell.
  struct Owner {
    MergeRange ref;
    std::uint32_t master_col = 0;
    std::size_t index = 0;
  };
  using Owners = std::unordered_map<std::uint32_t, std::vector<Owner>>;
  const auto index = [](Owners& owners) {
    for (auto& entry : owners) {
      std::vector<Owner>& list = entry.second;
      const auto by_col = [&list](std::uint32_t a, std::uint32_t b) { return list[a].master_col < list[b].master_col; };
      std::vector<std::uint32_t> order;
      sorted_index_order(order, static_cast<std::uint32_t>(list.size()), make_index_less(by_col));
      std::vector<Owner> sorted;
      sorted.reserve(list.size());
      for (const std::uint32_t i : order) {
        sorted.push_back(list[i]);
      }
      list = std::move(sorted);
    }
  };
  const auto owner = [](const Owners& owners, const SheetDecodeState::ExpCell& c) -> const std::size_t* {
    const auto row = owners.find(c.exp_row);
    if (row == owners.end()) {
      return nullptr;
    }
    const std::uint32_t at = c.exp_col.value_or(c.col);
    const auto after = std::upper_bound(row->second.begin(), row->second.end(), at,
                                        [](std::uint32_t col, const Owner& o) { return col < o.master_col; });
    if (after == row->second.begin() || (c.exp_col.has_value() && std::prev(after)->master_col != at)) {
      return nullptr;
    }
    const MergeRange& r = std::prev(after)->ref;
    return c.row >= r.first_row && c.row <= r.last_row && c.col >= r.first_col && c.col <= r.last_col
               ? &std::prev(after)->index
               : nullptr;
  };
  Owners arrays;
  for (const ArrayAnchor& a : state.array_anchors) {
    arrays[a.row].push_back(Owner{MergeRange{a.row, a.col, a.last_row, a.last_col}, a.col, 0U});
  }
  Owners groups;
  for (std::size_t i = 0; i < state.shared_formulas.size(); ++i) {
    const SheetDecodeState::SharedFormula& f = state.shared_formulas[i];
    groups[f.master_row].push_back(Owner{f.ref, f.master_col, i});
  }
  index(arrays);
  index(groups);
  std::vector<bool> resolved(state.shared_formulas.size(), false);
  Sheet& sheet = wb.sheet(sheet_index);
  for (const SheetDecodeState::ExpCell& cell : state.exp_cells) {
    const std::size_t* group = owner(groups, cell);
    if (group == nullptr || owner(arrays, cell) != nullptr) {
      continue;
    }
    const SheetDecodeState::SharedFormula* shared = &state.shared_formulas[*group];
    const std::string formula_text = DecodeFormulaText(
        ByteSpan{shared->rgce.data(), shared->rgce.size()}, ByteSpan{shared->rgcb.data(), shared->rgcb.size()},
        in.sheet_names, in.name_table, in.host_local_names, in.sheet_ranges, in.external_books, sheet_index, cell.row,
        cell.col, in.undecoded_formula_count, &wb.tables(), PtgBaseCell{cell.row, cell.col});
    if (formula_text.empty()) {
      continue;
    }
    const Cell* shell = sheet.cell_at(cell.row, cell.col);
    Value cached = shell != nullptr ? shell->cached_value : Value::blank();
    const std::string cached_text = cached.is_text() ? std::string(cached.as_text()) : std::string();
    RETURN_IF_ERROR(wb.set_loaded_cell_formula(
        sheet_index, cell.row, cell.col, wb.ingest_stored_formula(formula_text, Workbook::FormulaSource::kRendered),
        Workbook::FormulaSource::kRendered));
    if (cached.is_text()) {
      cached = Value::text(cached_text);  // the cell's own copy went with the shell
    }
    sheet.set_cell_cached_value(cell.row, cell.col, cached);
    sheet.set_cell_shared_formula_member(cell.row, cell.col);
    resolved[*group] = true;
  }
  for (std::size_t i = 0; i < state.shared_formulas.size(); ++i) {
    if (resolved[i]) {
      sheet.mutable_shared_formula_groups().push_back(SharedFormulaGroup{state.shared_formulas[i].ref});
    }
  }
  return Expected<void, Error>::Ok();
}

/// Counts a feature instance the sheet is loaded without, naming its kind.
void CountSkippedFeature(SheetDecodeState& state, std::string_view kind, std::size_t sheet_index) {
  ++state.skipped_features;
  StructuredLog("xlsb.reader.skipped")
      .field("kind", kind)
      .field("sheet", static_cast<std::int64_t>(sheet_index))
      .warn();
}

/// Refuses a cell record that follows an off-grid BrtRowHdr.
Expected<void, Error> CheckCellRowInGrid(const SheetDecodeState& state) {
  if (state.row_seen && state.current_row >= Sheet::kMaxRows) {
    return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb cell row out of range", kReadXlsbContext);
  }
  return Expected<void, Error>::Ok();
}

/// Classifies and decodes one worksheet record.
///
/// The switch below has no fall-through exit: every arm ends in a
/// `RecordDisposition`, and the `default` arm hands the record to
/// `ResolveUnmodelledRecord`. Because the function returns by value on
/// every path, an arm that ends without producing a disposition does not
/// compile, which is what keeps "decoded, retained, regenerated or
/// counted" exhaustive as records are added.
Expected<RecordDisposition, Error> DispatchSheetRecord(const XlsbRecord& rec, XlsbRecordType type,
                                                       const std::uint8_t* framed, std::size_t framed_size,
                                                       SheetDecodeState& state, std::size_t sheet_index, Workbook& wb,
                                                       const SheetDecodeInputs& in) {
  switch (type) {
    case XlsbRecordType::BrtBeginWsView: {
      // The first view is the modelled one; each later one is another
      // workbook window's, kept as `extra_views_xml`.
      SheetView* target = &wb.sheet(sheet_index).mutable_view();
      if (state.main_ws_view_seen) {
        state.extra_view = SheetView{};
        target = &state.extra_view;
        state.in_extra_ws_view = true;
      } else {
        state.main_ws_view_seen = true;
        state.in_main_ws_view = true;
      }
      std::uint32_t workbook_view = 0U;
      ASSIGN_OR_RETURN(auto known_mode, decode_ws_view(rec, *target, &workbook_view));
      if (!known_mode) {
        CountSkippedFeature(state, "sheet_view", sheet_index);
      }
      if (state.in_extra_ws_view) {
        state.extra_workbook_view = workbook_view;
      } else {
        state.main_workbook_view = workbook_view;
      }
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtWsProp: {
      ASSIGN_OR_RETURN(auto complete_or, decode_ws_prop(rec, wb.sheet(sheet_index), sheet_index));
      if (!complete_or) {
        StructuredLog("xlsb.record.dropped")
            .field("record_type", static_cast<std::int64_t>(type))
            .field("bytes", static_cast<std::int64_t>(framed_size))
            .field("reason", std::string_view("sheet properties outside <sheetPr>"))
            .warn();
        return RecordDisposition::kAccounted;
      }
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtWsFmtInfo: {
      if (!decode_ws_fmt_info(rec, wb.sheet(sheet_index))) {
        CountSkippedFeature(state, "format_defaults", sheet_index);
      }
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtPane: {
      SheetView* view = state.open_view(wb.sheet(sheet_index));
      if (view == nullptr) {
        return ResolveUnmodelledRecord(state, type, framed, framed_size);
      }
      ASSIGN_OR_RETURN(auto pane_or, decode_pane(rec, *view));
      return pane_or ? RecordDisposition::kModelled : ResolveUnmodelledRecord(state, type, framed, framed_size);
    }
    case XlsbRecordType::BrtSel: {
      SheetView* view = state.open_view(wb.sheet(sheet_index));
      if (view == nullptr) {
        return ResolveUnmodelledRecord(state, type, framed, framed_size);
      }
      return decode_selection(rec, *view) ? RecordDisposition::kModelled
                                          : ResolveUnmodelledRecord(state, type, framed, framed_size);
    }
    case XlsbRecordType::BrtRowHdr: {
      // BrtRowHdr ([MS-XLSB] §2.4.770): rw, ixfe, miyRw, two flag
      // bytes, fPhShow, then ccolspan. flags2 bit 0x40 (fGhostDirty) is
      // the sole row-style presence signal; ixfe is ignored without it.
      // Older minimal producers may provide only rw, which remains enough
      // for cell decoding.
      ByteSpan p = rec.payload;
      ASSIGN_OR_RETURN(auto row_or, read_u32(p));
      state.current_row = row_or;
      state.row_seen = true;
      // An off-grid header's layout is dropped; a cell under it is still refused.
      if (row_or >= Sheet::kMaxRows) {
        CountSkippedFeature(state, "row_layout", sheet_index);
        return RecordDisposition::kModelled;
      }
      if (p.size >= 9U) {
        auto row_style_xf_or = read_u32(p);
        auto height_or = read_u16(p);
        auto flags1_or = read_u8(p);
        auto flags2_or = read_u8(p);
        auto phonetic_show_or = read_u8(p);
        if (!row_style_xf_or || !height_or || !flags1_or || !flags2_or || !phonetic_show_or) {
          return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtRowHdr layout truncated",
                            kReadXlsbContext);
        }
        const std::uint8_t flags = flags2_or.value();
        const bool has_style = (flags & kRowGhostDirty) != 0U;
        // flags2 bit fUnsynced marks a custom height. A synced row's `miyRw` is the height Excel last drew it at;
        // it becomes an automatic height (`ht` without `customHeight`) only when it differs from the sheet default,
        // which ApplyDecodedRowHeaders decides once BrtWsFmtInfo is known.
        const bool has_height = (flags & kRowUnsynced) != 0U;
        RowLayout layout;
        layout.row = state.current_row;
        if (has_height) {
          layout.height = static_cast<double>(height_or.value()) / 20.0;
          layout.has_height = true;
          layout.custom_height = true;
        }
        layout.hidden = (flags & kRowZeroHeight) != 0U;
        layout.outline_level = static_cast<std::uint8_t>(flags & kRowOutlineLevelMask);
        layout.collapsed = (flags & kRowCollapsed) != 0U;
        layout.show_phonetic = (phonetic_show_or.value() & kRowPhoneticShow) != 0U;
        layout.has_style = has_style;
        layout.style_xf = has_style ? loaded_cell_xf(wb, row_style_xf_or.value()) : 0U;
        // Buffered until the record loop ends, so every header is charged.
        RETURN_IF_ERROR(ChargeLoad(state, sheet_index, sizeof(SheetDecodeState::DecodedRowHeader), 0U));
        state.row_headers.push_back(
            SheetDecodeState::DecodedRowHeader{layout,
                                               has_height || layout.hidden || layout.outline_level != 0U ||
                                                   layout.collapsed || layout.show_phonetic || has_style,
                                               has_height ? std::uint16_t{0U} : height_or.value()});
      }
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtColInfo: {
      // BrtColInfo ([MS-XLSB] §2.4.336): colFirst, colLast, coldx,
      // ixfe, flags(u16). coldx is in 1/256 standard digits.
      ByteSpan p = rec.payload;
      auto first_or = read_u32(p);
      auto last_or = read_u32(p);
      auto width_or = read_u32(p);
      auto style_xf_or = read_u32(p);
      auto flags_or = read_u16(p);
      if (!first_or || !last_or || !width_or || !style_xf_or || !flags_or) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtColInfo truncated", kReadXlsbContext);
      }
      // An off-grid or reversed span is dropped, as the .xlsx reader drops one.
      if (first_or.value() >= Sheet::kMaxCols || last_or.value() >= Sheet::kMaxCols ||
          first_or.value() > last_or.value()) {
        CountSkippedFeature(state, "column_layout", sheet_index);
        return RecordDisposition::kModelled;
      }
      ColumnLayout layout;
      layout.first = first_or.value();
      layout.last = last_or.value();
      layout.width = static_cast<double>(width_or.value()) / 256.0;
      layout.custom_width = (flags_or.value() & kColUserSet) != 0U;
      layout.has_width = width_or.value() != 0U || layout.custom_width;
      // BrtColInfo always carries ixfe; unlike OOXML there is no separate
      // style-presence bit. Treat the mandatory value as an effective style
      // (including ixfe=0), so an XLSB round-trip may canonicalize a
      // width/hidden-only span to explicit style 0 without changing its
      // rendering semantics.
      layout.has_style = true;
      layout.style_xf = loaded_cell_xf(wb, style_xf_or.value());
      layout.hidden = (flags_or.value() & kColHidden) != 0U;
      layout.outline_level = static_cast<std::uint8_t>((flags_or.value() >> kColOutlineShift) & kColOutlineLevelMask);
      layout.collapsed = (flags_or.value() & kColCollapsed) != 0U;
      layout.show_phonetic = (flags_or.value() & kColPhonetic) != 0U;
      wb.sheet(sheet_index).mutable_layout().columns.push_back(std::move(layout));
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtEndColInfos:
      // Cells decode after this record, so the spans must be canonical before
      // any of them consults the column formats. The writer regenerates it.
      normalize_column_spans(wb.sheet(sheet_index).mutable_layout());
      return RecordDisposition::kRegenerated;
    case XlsbRecordType::BrtMergeCell: {
      // BrtMergeCell ([MS-XLSB] §2.4.713): RfX = first/last row and
      // first/last column, all u32.  Containers are structural only; a
      // record may appear after sheet data and therefore must not depend on
      // the active BrtRowHdr state.
      ByteSpan p = rec.payload;
      auto rfx_or = read_rfx(p);
      if (!rfx_or) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtMergeCell truncated", kReadXlsbContext);
      }
      MergeRange rfx = rfx_or.value();
      // Reversed corners are normalised, as the .xlsx reader does.
      if (rfx.first_row > rfx.last_row) {
        std::swap(rfx.first_row, rfx.last_row);
      }
      if (rfx.first_col > rfx.last_col) {
        std::swap(rfx.first_col, rfx.last_col);
      }
      // An off-grid range is dropped, as the .xlsx reader drops one.
      if (!in_grid(rfx)) {
        CountSkippedFeature(state, "merge", sheet_index);
        return RecordDisposition::kModelled;
      }
      wb.sheet(sheet_index).mutable_merges().push_back(rfx);
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtHLink: {
      ASSIGN_OR_RETURN(const bool installed, decode_hyperlink(rec, wb.sheet(sheet_index)));
      if (!installed) {
        CountSkippedFeature(state, "hyperlink", sheet_index);
      }
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtCellBlank:
    case XlsbRecordType::BrtCellRk:
    case XlsbRecordType::BrtCellReal:
    case XlsbRecordType::BrtCellBool:
    case XlsbRecordType::BrtCellError:
    case XlsbRecordType::BrtCellSt:
    case XlsbRecordType::BrtCellRString:
    case XlsbRecordType::BrtCellIsst:
      RETURN_IF_ERROR(CheckCellRowInGrid(state));
      return DecodeLiteralCell(rec, type, state, sheet_index, wb, in.sst, in.text_storage);
    case XlsbRecordType::BrtFmlaNum:
    case XlsbRecordType::BrtFmlaString:
    case XlsbRecordType::BrtFmlaBool:
    case XlsbRecordType::BrtFmlaError: {
      if (!state.row_seen) {
        // The pending metadata named this record, which is dropped with it.
        state.pending_cell_meta = 0U;
        state.pending_value_meta = 0U;
        return RecordDisposition::kAccounted;
      }
      RETURN_IF_ERROR(CheckCellRowInGrid(state));
      // All four formula records share the same prefix:
      //   cell-header (8 bytes)
      //   value       (8 bytes for Num, XLWideString for String, 2
      //                bytes for Bool/Error: u8 result + u8 flags)
      //   flags       (u16 grbitFlags)
      //   ptgs        (CellParsedFormula = u32 cce + cce bytes of
      //                 Rgce + ... we just slice the remainder as
      //                 opaque bytes for now)
      ByteSpan p = rec.payload;
      ASSIGN_OR_RETURN(auto col, ReadCellHeader(p));
      if (const std::uint32_t ifmd = std::exchange(state.pending_cell_meta, 0U); ifmd != 0U) {
        state.cell_metadata.emplace_back(state.current_row, col.col, ifmd);
      }
      if (const std::uint32_t vm = std::exchange(state.pending_value_meta, 0U); vm != 0U) {
        state.value_metadata.push_back(RichErrorCell{state.current_row, col.col, vm});
      }
      // Decode the formula's cached result so we can PRESERVE it on the
      // cell even when the Ptg stream cannot be decoded to a formula.
      Value cached = Value::blank();
      switch (type) {
        case XlsbRecordType::BrtFmlaNum: {
          if (p.size < 8) {
            return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtFmlaNum value truncated",
                              kReadXlsbContext);
          }
          cached = DecodeStoredNumber(p.data, state);
          p.data += 8;
          p.size -= 8;
          break;
        }
        case XlsbRecordType::BrtFmlaString: {
          ASSIGN_OR_RETURN(auto s, read_xlwidestring(p));
          in.text_storage.push_back(std::move(s));
          cached = Value::text(in.text_storage.back());
          break;
        }
        case XlsbRecordType::BrtFmlaBool: {
          ASSIGN_OR_RETURN(auto b, read_u8(p));
          cached = Value::boolean(b != 0);
          break;
        }
        case XlsbRecordType::BrtFmlaError: {
          ASSIGN_OR_RETURN(auto b, read_u8(p));
          // Same `kErrorTable`-backed lookup the literal path uses.
          cached = Value::error(error_from_ooxml_code(static_cast<std::int32_t>(b)));
          break;
        }
        default:
          break;
      }
      // grbitFlags (u16); fAlwaysCalc is the `ca="1"` of `.xlsx`.
      if (p.size < 2) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb formula flags truncated", kReadXlsbContext);
      }
      const std::uint16_t grbit = load_u16(p.data);
      p.data += 2;
      p.size -= 2;
      if ((grbit & kFmlaAlwaysCalc) != 0U) {
        state.recalc_marked.push_back(CellAddress{state.current_row, col.col});
      }
      // CellParsedFormula: u32 cce (rgce byte length) + cce bytes of
      // Ptg stream + u32 cb + cb bytes of rgcb (the array-constant
      // extra-data area `PtgArray` consumes; empty for formulas with
      // no array literals).
      ByteSpan rgce;
      ByteSpan rgcb;
      RETURN_IF_ERROR(ReadCellParsedFormula(p, "formula", &rgce, &rgcb));
      if (rgce.size == 5U && rgce.data[0] == 0x01U) {
        state.exp_cells.push_back(SheetDecodeState::ExpCell{
            state.current_row, col.col, load_u32(rgce.data + 1),
            rgcb.size == 4U ? std::optional<std::uint32_t>(load_u32(rgcb.data)) : std::nullopt, state.cells_decoded});
      }
      const std::string formula_text = DecodeFormulaText(
          rgce, rgcb, in.sheet_names, in.name_table, in.host_local_names, in.sheet_ranges, in.external_books,
          sheet_index, state.current_row, col.col, in.undecoded_formula_count, &wb.tables(), std::nullopt);
      RETURN_IF_ERROR(ChargeLoad(state, sheet_index,
                                 sheet_load_write_bytes(wb.sheet(sheet_index), state.current_row, col.col, true),
                                 col.col));
      if (!formula_text.empty()) {
        // Register the real formula via the workbook-level entry so the
        // dep graph tracks it (matching the OOXML reader). The cached
        // value is preserved separately below.
        RETURN_IF_ERROR(
            wb.set_loaded_cell_formula(sheet_index, state.current_row, col.col,
                                       wb.ingest_stored_formula(formula_text, Workbook::FormulaSource::kRendered),
                                       Workbook::FormulaSource::kRendered));
      }
      // Always preserve the cached value (for undecodable formulas this
      // is the only correct datum the cell carries; for decoded ones it
      // matches Excel's stored result until the next recalc).
      if (!cached.is_blank()) {
        wb.sheet(sheet_index).set_cell_cached_value_borrowed(state.current_row, col.col, cached);
      }
      // Excel drops a formula cell's phonetic flag on load.
      col.show_phonetic = false;
      RETURN_IF_ERROR(CommitCell(wb, sheet_index, state, col, /*explicit_xf=*/true));
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtCellMeta: {
      // The cell-metadata index (the dynamic-array entry) of the next cell;
      // the record itself is re-derived by the writer.
      ByteSpan p = rec.payload;
      if (auto ifmd = read_u32(p); ifmd) {
        state.pending_cell_meta = ifmd.value();
      }
      return RecordDisposition::kRegenerated;
    }
    case XlsbRecordType::BrtValueMeta: {
      // The value-metadata index (the rich value) of the next cell; the
      // record itself is re-derived by the writer.
      ByteSpan p = rec.payload;
      if (auto vm = read_u32(p); vm) {
        state.pending_value_meta = vm.value();
      }
      return RecordDisposition::kRegenerated;
    }
    case XlsbRecordType::BrtArrFmla: {
      if (!state.row_seen) {
        return RecordDisposition::kAccounted;
      }
      // BrtArrFmla ([MS-XLSB], verified against a real Excel-produced
      // `xl/worksheets/sheetN.bin`): RfX (4 x u32: rwFirst, rwLast,
      // colFirst, colLast) + 1 reserved/flag byte + CellParsedFormula
      // (u32 cce + cce bytes rgce + u32 cb + cb bytes rgcb). This
      // record supplies the REAL Ptg tokens for a CSE / dynamic-array
      // formula whose anchor cell's own formula-result "shell" record
      // (BrtFmlaNum/String/Bool/Error, processed above) carries only a
      // `PtgExp` placeholder. Only the anchor cell (`rwFirst`,
      // `colFirst`) gets a formula string; the rest of the array range
      // (if any) has no formula of its own — matching the OOXML
      // reader's treatment of `t="array"` / dynamic-array spill
      // formulas, where only the anchor cell stores `<f>`.
      ByteSpan p = rec.payload;
      ASSIGN_OR_RETURN(const MergeRange rfx, read_rfx(p));
      const std::uint32_t rw_first = rfx.first_row;
      const std::uint32_t rw_last = rfx.last_row;
      const std::uint32_t col_first = rfx.first_col;
      const std::uint32_t col_last = rfx.last_col;
      // The RfX rect must lie inside the grid and be well-ordered on
      // BOTH axes before any of it is used: the anchor guard below is
      // an OR, so a rect reversed on only one axis would otherwise
      // still be recorded and wrap the size math in
      // `RegisterArraySpills`.
      if (rw_first >= Sheet::kMaxRows || rw_last >= Sheet::kMaxRows || col_first >= Sheet::kMaxCols ||
          col_last >= Sheet::kMaxCols || rw_last < rw_first || col_last < col_first) {
        return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb BrtArrFmla range out of bounds",
                          kReadXlsbContext);
      }
      if (p.size < 1) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtArrFmla flag truncated",
                          kReadXlsbContext);
      }
      if ((p.data[0] & kArrFmlaAlwaysCalc) == 0U) {
        state.arrays_without_aca.push_back(CellAddress{rw_first, col_first});
      }
      p.data += 1;
      p.size -= 1;
      ByteSpan rgce;
      ByteSpan rgcb;
      RETURN_IF_ERROR(ReadCellParsedFormula(p, "BrtArrFmla", &rgce, &rgcb));
      const std::string formula_text = DecodeFormulaText(
          rgce, rgcb, in.sheet_names, in.name_table, in.host_local_names, in.sheet_ranges, in.external_books,
          sheet_index, rw_first, col_first, in.undecoded_formula_count, &wb.tables(), std::nullopt);
      if (formula_text.empty()) {
        return RecordDisposition::kModelled;
      }
      // The anchor's shell record, read before this one, carries its cached value.
      const Cell* shell = wb.sheet(sheet_index).cell_at(rw_first, col_first);
      Value cached = shell != nullptr ? shell->cached_value : Value::blank();
      const std::string cached_text = cached.is_text() ? std::string(cached.as_text()) : std::string();
      RETURN_IF_ERROR(wb.set_loaded_cell_formula(
          sheet_index, rw_first, col_first, wb.ingest_stored_formula(formula_text, Workbook::FormulaSource::kRendered),
          Workbook::FormulaSource::kRendered));
      if (cached.is_text()) {
        cached = Value::text(cached_text);  // the cell's own copy went with the shell
      }
      wb.sheet(sheet_index).set_cell_cached_value(rw_first, col_first, cached);
      // Record the footprint for a second pass after the whole sheet
      // has been decoded (see `RegisterArraySpills`, called at the end
      // of this function). `BrtArrFmla` for the anchor `(rwFirst,
      // colFirst)` appears within the anchor's OWN row group in the
      // record stream, i.e. BEFORE the non-anchor rows' own cell
      // records (`rwLast > rwFirst` spans into rows not yet decoded).
      // Registering the spill immediately here would have those later
      // records' `set_cell_cached_value` calls silently repopulate the
      // phantom cells with their raw literal payload, which a
      // subsequent recalc's spill-commit would then see as "already
      // occupied" and surface `#SPILL!` instead of the real result.
      state.array_anchors.push_back(ArrayAnchor{rw_first, col_first, rw_last, col_last});
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtShrFmla: {
      // RfX + CellParsedFormula; the members are resolved once the sheet is read (`ResolveSharedFormulas`).
      ByteSpan p = rec.payload;
      ASSIGN_OR_RETURN(const MergeRange ref, read_rfx(p));
      if (ref.last_row >= Sheet::kMaxRows || ref.last_col >= Sheet::kMaxCols || ref.last_row < ref.first_row ||
          ref.last_col < ref.first_col) {
        return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb BrtShrFmla range out of bounds",
                          kReadXlsbContext);
      }
      ByteSpan rgce;
      ByteSpan rgcb;
      RETURN_IF_ERROR(ReadCellParsedFormula(p, "BrtShrFmla", &rgce, &rgcb));
      // Excel writes the record right after its master, whose PtgExp names itself; the group's first row and
      // column may have been overwritten.
      std::uint32_t master_row = ref.first_row;
      std::uint32_t master_col = ref.first_col;
      if (!state.exp_cells.empty()) {
        const SheetDecodeState::ExpCell& last = state.exp_cells.back();
        if (last.seq + 1U == state.cells_decoded && last.exp_row == last.row &&
            last.exp_col.value_or(last.col) == last.col && last.row >= ref.first_row && last.row <= ref.last_row &&
            last.col >= ref.first_col && last.col <= ref.last_col) {
          master_row = last.row;
          master_col = last.col;
        }
      }
      state.shared_formulas.push_back(SheetDecodeState::SharedFormula{
          ref, std::vector<std::uint8_t>(rgce.data, rgce.data + rgce.size),
          std::vector<std::uint8_t>(rgcb.data, rgcb.data + rgcb.size), master_row, master_col});
      return RecordDisposition::kModelled;
    }
    case XlsbRecordType::BrtTable: {
      DataTable table;
      if (!DecodeDataTableRecord(rec.payload, &table)) {
        // Counted as the .xlsx reader counts a data table it cannot adopt.
        ++state.skipped_features;
        StructuredLog("xlsb.reader.skipped")
            .field("kind", std::string_view("data_table"))
            .field("row", static_cast<std::int64_t>(state.current_row))
            .warn();
        return RecordDisposition::kAccounted;
      }
      // TABLECELL: the anchor's plain value record follows and carries its cached result.
      wb.sheet(sheet_index).mutable_data_tables().push_back(table);
      return RecordDisposition::kModelled;
    }
    default:
      return ResolveUnmodelledRecord(state, type, framed, framed_size);
  }
}
}  // namespace

std::vector<XlsbExternSheetEntry> ToExternSheetEntries(const std::vector<XlsbSheetRange>& sheet_ranges,
                                                       const std::vector<std::string>& sheet_names,
                                                       const XlsbExternalBooks& external_books, bool retain_addins) {
  std::vector<XlsbExternSheetEntry> entries;
  for (const XlsbSheetRange& range : sheet_ranges) {
    if (range.addin_names != nullptr && !retain_addins) {
      continue;
    }
    XlsbExternSheetEntry entry;
    const bool sheetless = range.itab_first == -2 && range.itab_last == -2;
    const auto in_book = [&sheet_names](std::int32_t itab) {
      return itab >= 0 && static_cast<std::size_t>(itab) < sheet_names.size();
    };
    entry.unresolved =
        range.external_book != 0U || (!sheetless && !(in_book(range.itab_first) && in_book(range.itab_last)));
    if (sheetless && range.addin_names != nullptr) {
      entry.addin_names = range.addin_names;
    }
    entry.deleted_sheet =
        range.external_book == 0U && range.itab_first == kXtiDeletedSheet && range.itab_last == kXtiDeletedSheet;
    if (!sheetless && !entry.unresolved) {
      entry.first = sheet_names[static_cast<std::size_t>(range.itab_first)];
      entry.last = sheet_names[static_cast<std::size_t>(range.itab_last)];
    }
    // Another workbook's entry keeps its link and that book's sheet names,
    // so the writer can re-point it at the saved link.
    if (range.external_book != 0U && range.external_book <= external_books.size()) {
      const std::vector<std::string>& sheets = external_books[range.external_book - 1U].sheet_names;
      const auto in_link = [&sheets](std::int32_t itab) {
        return itab >= 0 && static_cast<std::size_t>(itab) < sheets.size();
      };
      if (sheetless || (in_link(range.itab_first) && in_link(range.itab_last))) {
        entry.external_book = range.external_book;
        if (!sheetless) {
          entry.first = sheets[static_cast<std::size_t>(range.itab_first)];
          entry.last = sheets[static_cast<std::size_t>(range.itab_last)];
        }
      }
    }
    entries.push_back(std::move(entry));
  }
  return entries;
}

Expected<SheetDecodeState, Error> DecodeSheetBin(
    const std::vector<std::uint8_t>& body, std::size_t sheet_index, Workbook& wb, const SharedStringTable& sst,
    std::deque<std::string>& text_storage, const std::vector<std::string>& sheet_names,
    const std::vector<XlsbName>& name_table, const std::vector<XlsbSheetRange>& sheet_ranges,
    const XlsbExternalBooks& external_books, std::uint32_t* undecoded_formula_count, RichValueSet* rich_values,
    std::vector<DeferredSpillAnchor>* deferred, std::optional<std::size_t> verbatim_value_entries,
    std::uint64_t max_cell_bytes) {
  SheetDecodeState state(max_cell_bytes);
  const FeatureFormulaReadContext feature_ctx{sheet_names, name_table, sheet_ranges, external_books, sheet_index};
  const std::vector<std::size_t> host_local_names =
      local_name_positions(name_table, static_cast<std::int32_t>(sheet_index));
  const SheetDecodeInputs inputs{sst,
                                 text_storage,
                                 sheet_names,
                                 name_table,
                                 host_local_names,
                                 sheet_ranges,
                                 external_books,
                                 undecoded_formula_count};
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    const std::uint8_t* const framed = cursor.data;
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    const auto type = static_cast<XlsbRecordType>(rec.type);
    const auto framed_size = static_cast<std::size_t>(cursor.data - framed);
    if (type == XlsbRecordType::BrtHLink) {
      state.hyperlinks_seen = true;
    }
    if (state.in_tail && (state.in_user_sheet_views || rec.type == kBrtBeginUserShViews)) {
      // A custom view's margins, print options and filter are not the sheet's.
      state.in_user_sheet_views = true;
      RetainTailRecord(state, type, framed, framed_size);
      state.in_user_sheet_views = rec.type != kBrtEndUserShViews;
      continue;
    }
    if (state.in_tail) {
      ASSIGN_OR_RETURN(auto feature, DecodeTailFeature(cursor, framed, rec, state, wb.sheet(sheet_index), feature_ctx));
      if (feature) {
        continue;
      }
    }
    // Every record resolves to a disposition; the result is consumed rather
    // than discarded so that no record can pass through unclassified.
    ASSIGN_OR_RETURN(auto disposition,
                     DispatchSheetRecord(rec, type, framed, framed_size, state, sheet_index, wb, inputs));
    if (disposition == RecordDisposition::kAccounted) {
      ++state.dropped_records;
    }
    // Grammar phase advances after the record has been dispatched, so the
    // marker itself belongs to the phase it closes rather than the one it
    // opens.
    if (type == XlsbRecordType::BrtEndSheetData) {
      state.in_tail = true;
    } else if (type == XlsbRecordType::BrtEndWsView) {
      if (state.in_extra_ws_view) {
        if (!append_extra_view(wb.sheet(sheet_index).mutable_view(), state.main_workbook_view, state.extra_view,
                               state.extra_workbook_view)) {
          CountSkippedFeature(state, "sheet_view", sheet_index);
        }
        state.in_extra_ws_view = false;
      }
      state.in_main_ws_view = false;
    } else if (type == XlsbRecordType::BrtEndMergeCells) {
      state.merges_seen = true;
    }
  }
  // A stream without BrtEndColInfos still ends with canonical column spans.
  normalize_column_spans(wb.sheet(sheet_index).mutable_layout());
  ApplyDecodedRowHeaders(wb.sheet(sheet_index), state.row_headers);
  if (const std::uint32_t dropped_breaks =
          decode_print_records(state.tail.after_hyperlinks, wb.sheet(sheet_index).mutable_print_settings());
      dropped_breaks != 0U) {
    state.skipped_features += dropped_breaks;
    StructuredLog("xlsb.reader.skipped")
        .field("kind", std::string_view("page_break"))
        .field("sheet", static_cast<std::int64_t>(sheet_index))
        .field("count", static_cast<std::int64_t>(dropped_breaks))
        .warn();
  }
  drop_modelled_print_records(state.tail.after_hyperlinks, wb.sheet(sheet_index).print_settings());
  wb.sheet(sheet_index).apply_blank_slot_rule();
  take_range_protections14(state.tail.after_hyperlinks, state.protected_ranges);
  if (!state.protected_ranges.empty()) {
    write_protected_ranges(wb.sheet(sheet_index).mutable_raw_extensions(), state.protected_ranges);
  }
  if (!state.cell_watches.empty()) {
    write_cell_watches(wb.sheet(sheet_index).mutable_raw_extensions(), state.cell_watches);
  }
  if (state.scenarios) {
    write_scenarios(wb.sheet(sheet_index).mutable_raw_extensions(), std::move(*state.scenarios));
  }
  if (!state.ignored_errors.empty()) {
    write_ignored_errors(wb.sheet(sheet_index).mutable_raw_extensions(), state.ignored_errors);
  }
  if (rich_values != nullptr && deferred != nullptr) {
    const std::vector<RichErrorCell> error_cells =
        restore_opaque_rich_values(wb, sheet_index, state.value_metadata, *rich_values);
    restore_rich_error_cells(wb, sheet_index, error_cells, rich_values->errors, deferred);
  } else if (verbatim_value_entries.has_value()) {
    restore_verbatim_vms(wb, sheet_index, state.value_metadata, *verbatim_value_entries);
  }
  RETURN_IF_ERROR(ResolveSharedFormulas(wb, sheet_index, state, inputs));
  RETURN_IF_ERROR(RegisterArraySpills(wb, sheet_index, state.array_anchors));
  if (!state.tail.empty()) {
    std::vector<cf::ConditionalFormat>& formats = wb.sheet(sheet_index).mutable_conditional_formats();
    std::string dv_attrs = wb.sheet(sheet_index).validations_extra_attrs();
    for (std::vector<std::uint8_t>* slot :
         {&state.tail.before_merges, &state.tail.after_merges_before_hyperlinks, &state.tail.after_hyperlinks}) {
      take_x14_rules(*slot, feature_ctx, formats);
      apply_x14_data_bar_overlays(ByteSpan{slot->data(), slot->size()}, formats);
      take_x14_validations(*slot, feature_ctx, wb.sheet(sheet_index).mutable_validations(), &dv_attrs);
    }
    wb.sheet(sheet_index).set_validations_extra_attrs(std::move(dv_attrs));
    // Sparkline groups the records describe move into the sheet's extension XML.
    std::string ext_lst = wb.sheet(sheet_index).ext_lst_xml();
    take_sparkline_groups(state.tail, feature_ctx, ext_lst, &state.skipped_features);
    wb.sheet(sheet_index).set_ext_lst_xml(std::move(ext_lst));
    state.tail.extern_sheets = ToExternSheetEntries(sheet_ranges, sheet_names, external_books, /*retain_addins=*/true);
    wb.sheet(sheet_index).set_xlsb_tail(std::move(state.tail));
  }
  return state;
}

namespace {

/// One record of a macro sheet's stored values: a row header, a literal cell, or a formula cell's cached result
/// stored as its value. Any other record is not a stored value and is passed over.
Expected<void, Error> DecodeMacroSheetValueRecord(const XlsbRecord& rec, XlsbRecordType type, SheetDecodeState& state,
                                                  std::size_t sheet_index, Workbook& wb, const SharedStringTable& sst,
                                                  std::deque<std::string>& text_storage) {
  switch (type) {
    case XlsbRecordType::BrtRowHdr: {
      ByteSpan p = rec.payload;
      state.row_seen = false;
      ASSIGN_OR_RETURN(const std::uint32_t row, read_u32(p));
      if (row >= Sheet::kMaxRows) {
        return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb BrtRowHdr row out of range", kReadXlsbContext);
      }
      state.current_row = row;
      state.row_seen = true;
      return Expected<void, Error>::Ok();
    }
    case XlsbRecordType::BrtCellBlank:
    case XlsbRecordType::BrtCellRk:
    case XlsbRecordType::BrtCellReal:
    case XlsbRecordType::BrtCellBool:
    case XlsbRecordType::BrtCellError:
    case XlsbRecordType::BrtCellSt:
    case XlsbRecordType::BrtCellRString:
    case XlsbRecordType::BrtCellIsst: {
      ASSIGN_OR_RETURN(const RecordDisposition disposition,
                       DecodeLiteralCell(rec, type, state, sheet_index, wb, sst, text_storage));
      (void)disposition;
      return Expected<void, Error>::Ok();
    }
    case XlsbRecordType::BrtFmlaNum:
    case XlsbRecordType::BrtFmlaString:
    case XlsbRecordType::BrtFmlaBool:
    case XlsbRecordType::BrtFmlaError:
      break;
    default:
      return Expected<void, Error>::Ok();
  }
  if (!state.row_seen) {
    return Expected<void, Error>::Ok();
  }
  ByteSpan p = rec.payload;
  ASSIGN_OR_RETURN(auto col, ReadCellHeader(p));
  Value cached = Value::blank();
  if (type == XlsbRecordType::BrtFmlaNum) {
    if (p.size < 8U) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtFmlaNum value truncated", kReadXlsbContext);
    }
    cached = DecodeStoredNumber(p.data, state);
  } else if (type == XlsbRecordType::BrtFmlaString) {
    ASSIGN_OR_RETURN(auto text, read_xlwidestring(p));
    text_storage.push_back(std::move(text));
    cached = Value::text(text_storage.back());
  } else {
    ASSIGN_OR_RETURN(const std::uint8_t b, read_u8(p));
    cached = type == XlsbRecordType::BrtFmlaBool ? Value::boolean(b != 0U)
                                                 : Value::error(error_from_ooxml_code(static_cast<std::int32_t>(b)));
  }
  Sheet& sheet = wb.sheet(sheet_index);
  RETURN_IF_ERROR(ChargeLoad(state, sheet_index,
                             sheet_load_write_bytes(sheet, state.current_row, col.col, !cached.is_blank()), col.col));
  if (!cached.is_blank()) {
    sheet.set_cell_cached_value_borrowed(state.current_row, col.col, std::move(cached));
  }
  // Excel drops a formula cell's phonetic flag on load.
  col.show_phonetic = false;
  return CommitCell(wb, sheet_index, state, col, /*explicit_xf=*/false);
}

}  // namespace

SheetDecodeState DecodeMacroSheetValues(const std::vector<std::uint8_t>& body, std::size_t sheet_index, Workbook& wb,
                                        const SharedStringTable& sst, std::deque<std::string>& text_storage,
                                        std::uint64_t max_cell_bytes) {
  SheetDecodeState state(max_cell_bytes);
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    auto rec = read_record(cursor);
    if (!rec || static_cast<XlsbRecordType>(rec.value().type) == XlsbRecordType::BrtEndSheetData) {
      break;
    }
    const auto type = static_cast<XlsbRecordType>(rec.value().type);
    if (!DecodeMacroSheetValueRecord(rec.value(), type, state, sheet_index, wb, sst, text_storage)) {
      ++state.dropped_records;
    }
  }
  return state;
}

std::vector<PassthroughSharedString> RecordSheetSharedStrings(const std::vector<std::uint8_t>& body,
                                                              const SharedStringTable& sst) {
  PassthroughSharedStringRecorder recorder(sst.entries, sst.phonetic_for_entries, sst.phonetic_props_for_entries,
                                           sst.phonetic_pr_present_for_entries);
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    auto rec = read_record(cursor);
    if (!rec || static_cast<XlsbRecordType>(rec.value().type) == XlsbRecordType::BrtEndSheetData) {
      break;
    }
    if (static_cast<XlsbRecordType>(rec.value().type) != XlsbRecordType::BrtCellIsst) {
      continue;
    }
    ByteSpan p = rec.value().payload;
    if (!ReadCellHeader(p)) {
      continue;
    }
    if (const auto isst = read_u32(p)) {
      recorder.note(isst.value());
    }
  }
  return recorder.take();
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
