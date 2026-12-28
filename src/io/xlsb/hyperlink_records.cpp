#include "io/xlsb/hyperlink_records.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// @limit: format
constexpr std::uint32_t kMaxHyperlinkLocationUnits = 2083U;
// @limit: format
constexpr std::uint32_t kMaxHyperlinkTooltipUnits = 255U;
// @limit: format
constexpr std::uint32_t kMaxXlWideStringUnits = 32767U;

Expected<std::string, Error> ReadHyperlinkWideString(ByteSpan& cursor, const char* field, std::uint32_t max_units) {
  if (cursor.size < 4U) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                      std::string("xlsb BrtHLink ") + field + " length truncated", kReadXlsbContext);
  }
  const std::uint32_t cch = load_u32(cursor.data);
  if (cch > max_units) {
    return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt,
                      std::string("XLSB hyperlink ") + field + " exceeds string limit",
                      "context=xlsb_reader cch=" + std::to_string(cch));
  }
  return read_xlwidestring(cursor);
}

Expected<void, Error> EmitBoundedHyperlinkWideString(std::vector<std::uint8_t>& dst, std::string_view text,
                                                     std::uint32_t max_units, const char* field) {
  const std::size_t start = dst.size();
  emit_xlwidestring(dst, text);
  const std::uint32_t cch = load_u32(dst.data() + start);
  if (cch > max_units) {
    dst.resize(start);
    return make_error(FormulonErrorCode::kInvalidArgument,
                      std::string("XLSB hyperlink ") + field + " exceeds string limit",
                      "context=xlsb_sheet_writer cch=" + std::to_string(cch));
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<bool, Error> decode_hyperlink(const XlsbRecord& rec, Sheet& sheet) {
  // BrtHLink ([MS-XLSB] §2.4.494): RfX followed by a non-null
  // relationship id and three XLWideStrings (location, tooltip,
  // display). A present-but-empty relationship id is the internal
  // hyperlink form; external links must resolve that id through the
  // sheet relationship part after the record stream is decoded.
  ByteSpan p = rec.payload;
  auto rfx_or = read_rfx(p);
  if (!rfx_or) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtHLink range truncated", kReadXlsbContext);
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
  if (!Sheet::rect_in_grid(rfx.first_row, rfx.first_col, rfx.last_row, rfx.last_col)) {
    return false;
  }
  // `read_xlnullablewidestring` maps a null id and an empty one to `""`; only a present id has a length limit.
  if (p.size < 4U) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtHLink relationship id truncated",
                      kReadXlsbContext);
  }
  const std::uint32_t rel_len = load_u32(p.data);
  // A null id reads as no relationship, as an .xlsx hyperlink without r:id.
  if (rel_len != 0xFFFFFFFFU && rel_len > kMaxXlWideStringUnits) {
    return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, "xlsb BrtHLink relationship id exceeds string limit",
                      "context=xlsb_reader cch=" + std::to_string(rel_len));
  }
  ASSIGN_OR_RETURN(auto rid, read_xlnullablewidestring(p));
  // A location or tooltip past the length a save writes still loads; only the string's own limit refuses it.
  ASSIGN_OR_RETURN(auto location, ReadHyperlinkWideString(p, "location", kMaxXlWideStringUnits));
  ASSIGN_OR_RETURN(auto tooltip, ReadHyperlinkWideString(p, "tooltip", kMaxXlWideStringUnits));
  ASSIGN_OR_RETURN(auto display, ReadHyperlinkWideString(p, "display", kMaxXlWideStringUnits));
  // Trailing bytes mean an unknown layout, so the fields read above are not trusted.
  if (p.size != 0U) {
    return false;
  }
  Hyperlink hyperlink;
  hyperlink.row = rfx.first_row;
  hyperlink.col = rfx.first_col;
  hyperlink.last_row = rfx.last_row;
  hyperlink.last_col = rfx.last_col;
  hyperlink.rid = std::move(rid);
  hyperlink.location = std::move(location);
  hyperlink.tooltip = std::move(tooltip);
  hyperlink.display = std::move(display);
  sheet.mutable_hyperlinks().push_back(std::move(hyperlink));
  return true;
}

Expected<void, Error> emit_hyperlink(std::vector<std::uint8_t>& dst, const Hyperlink& hyperlink, std::string_view rid) {
  if (!Sheet::rect_in_grid(hyperlink.row, hyperlink.col, hyperlink.last_row, hyperlink.last_col)) {
    return make_error(FormulonErrorCode::kInvalidArgument, "XLSB hyperlink rectangle is outside the grid",
                      "context=xlsb_sheet_writer row=" + std::to_string(hyperlink.row) +
                          " col=" + std::to_string(hyperlink.col) + " last_row=" + std::to_string(hyperlink.last_row) +
                          " last_col=" + std::to_string(hyperlink.last_col));
  }
  std::vector<std::uint8_t> payload;
  emit_rfx(payload, MergeRange{hyperlink.row, hyperlink.col, hyperlink.last_row, hyperlink.last_col});
  // RelID is always present in BrtHLink. Empty-but-present is the internal
  // hyperlink form; a null id is skipped on read.
  RETURN_IF_ERROR(EmitBoundedHyperlinkWideString(payload, rid, kMaxXlWideStringUnits, "relationship id"));
  RETURN_IF_ERROR(EmitBoundedHyperlinkWideString(payload, hyperlink.location, kMaxHyperlinkLocationUnits, "location"));
  RETURN_IF_ERROR(EmitBoundedHyperlinkWideString(payload, hyperlink.tooltip, kMaxHyperlinkTooltipUnits, "tooltip"));
  RETURN_IF_ERROR(EmitBoundedHyperlinkWideString(payload, hyperlink.display, kMaxXlWideStringUnits, "display"));
  emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtHLink), payload);
  return Expected<void, Error>::Ok();
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
