// MS-XLSB worksheet cell-record decoding: the common cell header, literal
// value records, Ptg-stream-to-formula-text conversion for formula cells, a
// macro sheet's stored values, and the shared-string indices a sheet holds.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/cell_parser.h"
#include "io/package_reader_common.h"
#include "io/sheet_reader.h"
#include "io/sst_reader.h"
#include "io/text_runs.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/rich_str.h"
#include "io/xlsb/run_fonts.h"
#include "io/xlsb/sheet_reader.h"
#include "io/xlsb/sheet_reader_internal.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// True when `ptgs` is the placeholder Excel stores in a cell whose real
/// tokens live in a separate record: a lone `PtgExp` (`0x01`) naming the
/// owning anchor. Both the anchor and the phantoms of an array or
/// dynamic-array formula carry it, as does every member of a shared
/// formula; `BrtArrFmla` or `BrtShrFmla` supplies the tokens out-of-band,
/// so the shell is the expected encoding rather than a Ptg the decoder
/// failed on.
///
/// It is only ever the whole stream — it takes no operands and cannot
/// combine with another token — so testing the first byte classifies
/// the record.
bool IsAnchorShellFormula(ByteSpan ptgs) {
  return ptgs.size != 0U && ptgs.data[0] == 0x01U;
}
}  // namespace

namespace detail {

/// Attempts to decode the `rgce` Ptg byte stream into an Excel formula
/// text (with a leading `=`). Returns the formula text on success, or an
/// empty string when the stream uses a token outside the supported set
/// (a structured-log diagnostic records the reason). On the empty-string
/// path the caller PRESERVES the cell's cached value and stores no
/// formula, so the cell still displays the correct cached result instead
/// of a fabricated formula that would recalc to `#NAME?`.
///
/// An anchor shell returns empty as well, but neither logs nor counts:
/// `undecoded_formula_count` states that the reader could not recover a
/// formula the source carried, and for a shell there is no formula at
/// that position to recover. The record that does carry the tokens is
/// decoded on its own. A shell whose owning record the reader does not
/// model instead surfaces through that record's own disposition, so the
/// loss is still reported — just not as a decode failure here.
std::string DecodeFormulaText(ByteSpan ptg_bytes, ByteSpan rgcb, const std::vector<std::string>& sheet_names,
                              const std::vector<XlsbName>& name_table, const std::vector<std::size_t>& host_local_names,
                              const std::vector<XlsbSheetRange>& sheet_ranges, const XlsbExternalBooks& external_books,
                              std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                              std::uint32_t* undecoded_formula_count, const std::vector<TableMetadata>* tables,
                              std::optional<PtgBaseCell> base) {
  if (IsAnchorShellFormula(ptg_bytes)) {
    return {};
  }
  Arena arena(kDefaultArenaChunkBytes, kMaxLoadArenaBytes);
  parser::FormulaWhitespace whitespace;
  // A cell's own tokens keep each area's stored corner order, as Excel reads them; shared members are still ordered.
  auto ast_or = decode_ptgs(ptg_bytes, rgcb, arena, sheet_names, name_table, sheet_ranges, external_books,
                            static_cast<std::int32_t>(sheet_index), base, &whitespace, tables,
                            /*sx_name=*/nullptr, &host_local_names, /*keep_area_order=*/!base.has_value());
  if (!ast_or) {
    StructuredLog("xlsb.formula.not_decoded")
        .field("sheet_index", static_cast<std::int64_t>(sheet_index))
        .field("row", static_cast<std::int64_t>(row))
        .field("col", static_cast<std::int64_t>(col))
        .field("ptg_bytes", static_cast<std::int64_t>(ptg_bytes.size))
        .field("reason", ast_or.error().message())
        .warn();
    if (undecoded_formula_count != nullptr) {
      ++*undecoded_formula_count;
    }
    return {};
  }
  std::string out("=");
  out.append(parser::format_formula(*ast_or.value(), &whitespace));
  return out;
}

/// Reads the eight-byte cell header common to every cell record:
///   * column   : u32 (zero-based)
///   * iStyleRef: u24 (index into `StylesTable::cell_xfs`)
///   * fPhShow  : u8  (Phonetic-text flag; bit 0)
///
/// Returns the column index and style-xf index, and advances the
/// cursor past the header.
Expected<CellHeaderInfo, Error> ReadCellHeader(ByteSpan& cursor) {
  ASSIGN_OR_RETURN(auto col, read_u32(cursor));
  if (col >= Sheet::kMaxCols) {
    return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb cell header column out of range",
                      kReadXlsbContext);
  }
  // iStyleRef (3 bytes, little-endian) + fPhShow (1 byte) = 4 bytes.
  if (cursor.size < 4) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb cell header truncated (style/phonetic)",
                      kReadXlsbContext);
  }
  const std::uint32_t xf_index = load_u24(cursor.data);
  const bool show_phonetic = (cursor.data[3] & 0x01U) != 0U;
  cursor.data += 4;
  cursor.size -= 4;
  return CellHeaderInfo{col, xf_index, show_phonetic};
}

}  // namespace detail

namespace {

/// Stores `xf_index` on `(sheet_index, row, col)` when it differs from
/// the default xf (`0`); a value record's default style is implicit.
Expected<void, Error> ApplyXfIndex(Workbook& wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                   std::uint32_t xf_index) {
  if (xf_index == 0) {
    return Expected<void, Error>::Ok();
  }
  return wb.set_cell_xf_index(sheet_index, row, col, xf_index);
}
}  // namespace

namespace detail {

/// Stores the cell's xf and counts it as decoded. Value records skip the
/// default xf (`0`); blank and formula records store it explicitly.
Expected<void, Error> ChargeLoad(SheetDecodeState& state, std::size_t sheet_index, std::uint64_t bytes,
                                 std::uint32_t col) {
  return ChargeLoadAt(state, sheet_index, bytes, state.current_row, col);
}

Expected<void, Error> ChargeLoadAt(SheetDecodeState& state, std::size_t sheet_index, std::uint64_t bytes,
                                   std::uint32_t row, std::uint32_t col) {
  if (!state.load_budget.would_exceed(bytes)) {
    return state.load_budget.consume(bytes);
  }
  std::string prefix(kReadXlsbContext);
  prefix.append(" sheet_index=");
  prefix.append(std::to_string(sheet_index));
  return charge_sheet_load(state.load_budget, bytes, prefix, row, col);
}

Expected<void, Error> CommitCell(Workbook& wb, std::size_t sheet_index, SheetDecodeState& state,
                                 const CellHeaderInfo& header, bool explicit_xf) {
  // The phonetic flag first, so a phonetic blank is a stored cell before it
  // takes its xf.
  if (header.show_phonetic) {
    wb.sheet(sheet_index).set_cell_show_phonetic(state.current_row, header.col, true);
  }
  const std::uint32_t xf_index = loaded_cell_xf(wb, header.xf_index);
  if (explicit_xf) {
    RETURN_IF_ERROR(wb.set_cell_xf_index(sheet_index, state.current_row, header.col, xf_index));
  } else {
    RETURN_IF_ERROR(ApplyXfIndex(wb, sheet_index, state.current_row, header.col, xf_index));
  }
  ++state.cells_decoded;
  return Expected<void, Error>::Ok();
}

/// Slices a `CellParsedFormula` (u32 cce + rgce, then an optional u32 cb + rgcb
/// when at least four bytes remain); `what` names the record in error text.
Expected<void, Error> ReadCellParsedFormula(ByteSpan& p, const char* what, ByteSpan* rgce, ByteSpan* rgcb) {
  ASSIGN_OR_RETURN(const std::uint32_t cce, read_u32(p));
  if (!take_span(p, cce, rgce)) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                      std::string("xlsb ") + what + " rgce length exceeds payload", kReadXlsbContext);
  }
  *rgcb = ByteSpan{};
  if (p.size >= 4) {
    ASSIGN_OR_RETURN(const std::uint32_t cb, read_u32(p));
    if (cb > p.size) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                        std::string("xlsb ") + what + " rgcb length exceeds payload", kReadXlsbContext);
    }
    *rgcb = ByteSpan{p.data, cb};
  }
  return Expected<void, Error>::Ok();
}

Value DecodeStoredNumber(const std::uint8_t* p, SheetDecodeState& state) {
  const double number = load_f64(p);
  if (!std::isfinite(number)) {
    ++state.skipped_features;
    StructuredLog("xlsb.cell.non_finite").field("row", static_cast<std::int64_t>(state.current_row)).warn();
  }
  return stored_cell_number(number);
}

/// Decodes one literal cell record (blank, RK, real, bool, error, inline or
/// shared string): the cell header, the value, then the style commit. A
/// blank stores its xf explicitly; the value records skip the default one.
Expected<RecordDisposition, Error> DecodeLiteralCell(const XlsbRecord& rec, XlsbRecordType type,
                                                     SheetDecodeState& state, std::size_t sheet_index, Workbook& wb,
                                                     const SharedStringTable& sst,
                                                     std::deque<std::string>& text_storage) {
  // A pending `BrtCellMeta` names this record; a literal cell carries no formula for it to mark.
  state.pending_cell_meta = 0U;
  if (!state.row_seen) {
    state.pending_value_meta = 0U;
    return RecordDisposition::kAccounted;
  }
  ByteSpan p = rec.payload;
  ASSIGN_OR_RETURN(auto col, ReadCellHeader(p));
  if (const std::uint32_t vm = std::exchange(state.pending_value_meta, 0U); vm != 0U) {
    state.value_metadata.push_back(RichErrorCell{state.current_row, col.col, vm});
  }
  Value value = Value::blank();
  std::uint32_t sst_index = 0;
  std::vector<TextRun> format;
  switch (type) {
    case XlsbRecordType::BrtCellRk: {
      ASSIGN_OR_RETURN(auto rk, read_u32(p));
      value = Value::number(decode_rk_number(rk));
      break;
    }
    case XlsbRecordType::BrtCellReal: {
      if (p.size < 8) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtCellReal payload truncated",
                          kReadXlsbContext);
      }
      value = DecodeStoredNumber(p.data, state);
      break;
    }
    case XlsbRecordType::BrtCellBool: {
      ASSIGN_OR_RETURN(auto b, read_u8(p));
      value = Value::boolean(b != 0);
      break;
    }
    case XlsbRecordType::BrtCellError: {
      ASSIGN_OR_RETURN(auto code, read_u8(p));
      // Map the OOXML wire code to `ErrorCode` via the single
      // `kErrorTable`-backed lookup shared with the writer, so this
      // path stays symmetric with `ooxml_code()` (see
      // `error_from_ooxml_code` in `value.h`).
      value = Value::error(error_from_ooxml_code(static_cast<std::int32_t>(code)));
      break;
    }
    case XlsbRecordType::BrtCellSt: {
      ASSIGN_OR_RETURN(auto str, read_xlwidestring(p));
      text_storage.push_back(std::move(str));
      value = Value::text(text_storage.back());
      break;
    }
    case XlsbRecordType::BrtCellRString: {
      ASSIGN_OR_RETURN(RichStr str, read_rich_str(p));
      format = normalized_item_runs(text_runs_of(str, wb.styles().fonts));
      text_storage.push_back(std::move(str.text));
      value = Value::text(text_storage.back());
      break;
    }
    case XlsbRecordType::BrtCellIsst: {
      ASSIGN_OR_RETURN(sst_index, read_u32(p));
      // An index past the table reads as a blank record: the coordinate keeps only its style.
      if (sst_index < sst.entries.size()) {
        value = Value::text(sst.entries[sst_index]);
        format = sst.format_for_entries[sst_index];
      }
      break;
    }
    default:
      break;
  }
  Sheet& sheet = wb.sheet(sheet_index);
  const bool blank_record =
      type == XlsbRecordType::BrtCellBlank || (type == XlsbRecordType::BrtCellIsst && sst_index >= sst.entries.size());
  if (blank_record && !col.show_phonetic && !sheet.has_cell(state.current_row, col.col)) {
    // A blank formatted coordinate is a style run of its xf, 0 included; the
    // explicit-default rule runs once the layout is applied.
    RETURN_IF_ERROR(
        ChargeLoad(state, sheet_index, sheet_load_write_bytes(sheet, state.current_row, col.col, false), col.col));
    const std::size_t added = sheet.load_style_run(state.current_row, col.col, loaded_cell_xf(wb, col.xf_index));
    RETURN_IF_ERROR(ChargeLoad(state, sheet_index, added * kSheetLoadRunBytes, col.col));
    ++state.cells_decoded;
    return RecordDisposition::kModelled;
  }
  // A guide, or the properties an item stores without one.
  const bool sst_guide =
      type == XlsbRecordType::BrtCellIsst && sst_index < sst.phonetic_for_entries.size() &&
      (!sst.phonetic_for_entries[sst_index].empty() || sst.phonetic_pr_present_for_entries[sst_index]);
  if (!blank_record && !value.is_blank() && !col.show_phonetic && !sst_guide && format.empty()) {
    // A plain literal onto an absent coordinate: value and xf in one write, charged once it is known to be new.
    const std::uint32_t xf_index = loaded_cell_xf(wb, col.xf_index);
    bool row_created = false;
    if (sheet.load_literal_cell(state.current_row, col.col, value,
                                xf_index != 0U ? std::optional<std::uint32_t>(xf_index) : std::nullopt,
                                Sheet::LoadedLiteral::kCachedValue, state.row_reserve, &row_created)) {
      RETURN_IF_ERROR(
          ChargeLoad(state, sheet_index, kSheetLoadCellBytes + (row_created ? kSheetLoadRowBytes : 0U), col.col));
      ++state.cells_decoded;
      return RecordDisposition::kModelled;
    }
  }
  format = cell_format_runs(std::move(format), wb, loaded_cell_xf(wb, col.xf_index));
  RETURN_IF_ERROR(
      ChargeLoad(state, sheet_index,
                 sheet_load_write_bytes(sheet, state.current_row, col.col, !value.is_blank() || col.show_phonetic) +
                     text_run_load_bytes(sst_guide ? &sst.phonetic_for_entries[sst_index] : nullptr, format),
                 col.col));
  // A blank record onto a stored cell replaces its content; onto an absent
  // phonetic coordinate there is nothing to clear.
  if (!blank_record || sheet.has_cell(state.current_row, col.col)) {
    sheet.set_cell_cached_value_borrowed(state.current_row, col.col, std::move(value));
  }
  // Attached after the value, mirroring the OOXML reader: every
  // value-mutating setter clears the annotation, so the order is
  // load-bearing. Skipped when the entry carries neither so an
  // unannotated cell keeps its default-constructed run vector.
  if (sst_guide) {
    if (!sst.phonetic_for_entries[sst_index].empty()) {
      sheet.set_cell_phonetic_runs(state.current_row, col.col, sst.phonetic_for_entries[sst_index]);
    }
    sheet.set_cell_phonetic_props(state.current_row, col.col, sst.phonetic_props_for_entries[sst_index],
                                  sst.phonetic_pr_present_for_entries[sst_index]);
  }
  RETURN_IF_ERROR(CommitCell(wb, sheet_index, state, col, /*explicit_xf=*/type == XlsbRecordType::BrtCellBlank));
  // After the xf, whose write would otherwise edit the fonts of the runs.
  if (!format.empty()) {
    sheet.set_cell_format_runs(state.current_row, col.col, std::move(format));
  }
  return RecordDisposition::kModelled;
}

}  // namespace detail

using detail::ChargeLoad;
using detail::CommitCell;
using detail::DecodeLiteralCell;
using detail::DecodeStoredNumber;
using detail::ReadCellHeader;
using detail::RecordDisposition;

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
                                           sst.phonetic_pr_present_for_entries, sst.format_for_entries);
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
