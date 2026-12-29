#include "io/xlsb/table_records.h"

#include <array>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "auto_filter.h"
#include "cell_style_save_plan.h"
#include "io/auto_filter_xml.h"
#include "io/ooxml_defs.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/cf_x14_link.h"
#include "io/xlsb/dxf_props.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/rgce_walk.h"
#include "io/xlsb/sheet_reader.h"
#include "io/xlsb/table_records_internal.h"
#include "io/xml_utils.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

enum : std::uint16_t {
  kBrtEndList = 344,
  kBrtBeginListCols = 345,
  kBrtEndListCols = 346,
  kBrtEndListCol = 348,
  kBrtListCCFmla = 351,
  kBrtListTrFmla = 352,
  kBrtList14 = 1111,
};

// ACUID ([MS-XLSB] 2.4.2 BrtACBegin, 2.4.857 BrtUid): the revision uid OOXML
// spells `xr:uid` / `xr3:uid`.
constexpr std::string_view kXr3Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3";

// BrtBeginList flag bits ([MS-XLSB] 2.4.100).
constexpr std::uint32_t kShownTotalRow = 0x01U;
constexpr std::uint32_t kSingleCell = 0x02U;
constexpr std::uint32_t kForceInsertToBeVisible = 0x04U;
constexpr std::uint32_t kInsertRowInsCells = 0x08U;
constexpr std::uint32_t kPublished = 0x10U;

// ListType ([MS-XLSB] 2.5.89).
constexpr std::uint32_t kLtRange = 0U;
constexpr std::uint32_t kLtXml = 2U;
constexpr std::uint32_t kLtExtData = 3U;

// BrtListCCFmla / BrtListTrFmla fArray.
constexpr std::uint8_t kFmlaArray = 0x02U;

// `<x14:table>` (alt text) extension of a table, the OOXML twin of BrtList14.
constexpr std::string_view kTableAltTextExtUri = "{504A1905-F514-4f6f-8877-14C23A59335A}";

// ListTotalRowFunction ([MS-XLSB] 2.5.88) indexed by value.
constexpr std::string_view kTotalsFunctions[] = {"",    "average", "count",  "countNums", "max",
                                                 "min", "sum",     "stdDev", "var",       "custom"};
constexpr std::uint32_t kIltaCustom = 9U;

// BrtBeginList's six dxf ids, in record order, and the attributes holding them.
// Record order; `kTableDxfSchemaOrder` lists them in CT_Table attribute order.
constexpr std::string_view kTableDxfAttrs[] = {"headerRowDxfId",       "dataDxfId",
                                               "totalsRowDxfId",       "tableBorderDxfId",
                                               "headerRowBorderDxfId", "totalsRowBorderDxfId"};
constexpr std::size_t kTableDxfSchemaOrder[] = {0, 1, 2, 4, 3, 5};
constexpr std::string_view kTableStyleAttrs[] = {"headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle"};
// BrtBeginListCol's totals dxf id and cell styles, each after its header slot (the data dxf id is
// TableColumn::data_dxf_id). Excel refuses a file whose column carries a header dxf or header cell
// style, so those slots are never read into the model and are written empty.
constexpr std::string_view kColumnTotalsDxfAttr = "totalsRowDxfId";
constexpr std::string_view kColumnStyleAttrs[] = {"dataCellStyle", "totalsRowCellStyle"};

using Attrs = std::vector<std::pair<std::string, std::string>>;

Error Unsupported(std::uint16_t type) {
  return make_error(FormulonErrorCode::kIoXlsbUnknownRecord, "xlsb table part carries a record outside the model",
                    "context=xlsb_table record_id=" + std::to_string(type));
}

Error Corrupt(const char* message) {
  return make_error(FormulonErrorCode::kIoXlsbRecordCorrupt, message, "context=xlsb_table");
}

/// Splits model attribute text (` name="value"` pairs) into unescaped pairs.
Attrs ParseAttrs(std::string_view text) {
  Attrs out;
  if (text.empty()) {
    return out;
  }
  std::string doc_text("<x");
  doc_text.append(text);
  doc_text.append("/>");
  pugi::xml_document doc;
  if (!doc.load_buffer(doc_text.data(), doc_text.size(), pugi::parse_default, pugi::encoding_utf8)) {
    return out;
  }
  for (pugi::xml_attribute attr : doc.first_child().attributes()) {
    out.emplace_back(attr.name(), attr.value());
  }
  return out;
}

const std::string* FindAttr(const Attrs& attrs, std::string_view name) {
  for (const auto& [key, value] : attrs) {
    if (key == name) {
      return &value;
    }
  }
  return nullptr;
}

std::uint32_t DxfAttr(const Attrs& attrs, std::string_view name) {
  const std::string* value = FindAttr(attrs, name);
  if (value == nullptr || value->empty()) {
    return kNoDxf;
  }
  std::uint32_t parsed = 0;
  for (const char c : *value) {
    if (!strings::is_ascii_digit(c) || parsed > 0x0FFFFFFFU) {
      return kNoDxf;
    }
    parsed = parsed * 10U + static_cast<std::uint32_t>(c - '0');
  }
  return parsed;
}

bool BoolAttr(const Attrs& attrs, std::string_view name) {
  const std::string* value = FindAttr(attrs, name);
  return value != nullptr && parse_xsd_bool(*value, false);
}

std::optional<std::string_view> NullableAttr(const Attrs& attrs, std::string_view name) {
  const std::string* value = FindAttr(attrs, name);
  if (value == nullptr) {
    return std::nullopt;
  }
  return std::string_view(*value);
}

void AppendText(std::string& out, std::string_view name, const std::string& value) {
  if (!value.empty()) {
    append_xml_attr(out, name, value);
  }
}

/// Splits a ListParsedFormula off `payload` (after its flag byte) as bytes.
Expected<std::vector<std::uint8_t>, Error> ReadFormulaBytes(ByteSpan payload) {
  ASSIGN_OR_RETURN(const std::uint8_t flags, read_u8(payload));
  if ((flags & kFmlaArray) != 0U) {
    // An array calculated column has no model spelling.
    return Unsupported(kBrtListCCFmla);
  }
  return std::vector<std::uint8_t>(payload.data, payload.data + payload.size);
}

/// Sizes the token at `cur`: also a table reference, an array constant and a mem area, which `RgceCursor::Load`
/// refuses. False when it cannot be stepped over.
bool LoadTableToken(detail::RgceCursor& cur) {
  constexpr std::size_t kListPayload = 13;
  constexpr std::size_t kArrayPayload = 14;
  constexpr std::size_t kMemPayload = 6;
  const std::size_t left = cur.cce - cur.i - 1U;
  const std::uint8_t op = cur.Op();
  const std::uint8_t kind = cur.Kind();
  if (op == kPtgList && left > 0U && cur.rgce[cur.i + 1U] == kEptgList) {
    cur.size = kListPayload;
  } else if (op >= 0x20U && op < 0x80U && kind == (kPtgArray & 0x1FU)) {
    cur.size = kArrayPayload;
  } else if (op >= 0x20U && op < 0x80U && kind >= (kPtgMemArea & 0x1FU) && kind <= 0x08U) {
    cur.size = kMemPayload;
  } else {
    return cur.Load();
  }
  return cur.size <= left;
}

/// Adds the cells a BrtListCCFmla / BrtListTrFmla payload names to `out`: its cell and area operands. A table
/// reference and a name follow the model, so they add none.
void CollectFormulaCells(ByteSpan payload, detail::TableFormulaCells& out) {
  constexpr std::size_t kRgceOffset = 5;  // flag byte, cce
  if (payload.size < kRgceOffset || load_u32(payload.data + 1) > payload.size - kRgceOffset) {
    out.unknown = true;
    return;
  }
  for (detail::RgceCursor cur{payload.data + kRgceOffset, load_u32(payload.data + 1)}; !cur.Done(); cur.Advance()) {
    const std::uint8_t kind = cur.Kind();
    // PtgRefN / PtgAreaN are offsets from a cell the part does not give.
    if (!LoadTableToken(cur) || (cur.Op() >= 0x20U && (kind == 0x0CU || kind == 0x0DU))) {
      out.unknown = true;
      return;
    }
    const bool three_d = kind == 0x1AU || kind == 0x1BU;
    const bool area = kind == 0x05U || kind == 0x1BU;
    if (cur.Op() < 0x20U || (!three_d && !area && kind != 0x04U)) {
      continue;
    }
    detail::TableFormulaCells::Operand operand;
    const std::uint8_t* at = cur.rgce + cur.i + 1U;
    if (three_d) {
      operand.ixti = load_u16(at);
      at += 2;
    }
    const auto col = [](const std::uint8_t* p) { return static_cast<std::uint32_t>(load_u16(p) & kPtgColumnMask); };
    operand.rect = area ? normalized(MergeRange{load_u32(at), col(at + 8), load_u32(at + 4), col(at + 10)})
                        : MergeRange{load_u32(at), col(at + 4), load_u32(at), col(at + 4)};
    out.operands.push_back(operand);
  }
}

/// `<sortState>` text for a decoded SORTSTATE block.
std::string SortStateXml(const SortState& sort) {
  AutoFilter carrier;
  carrier.sort = sort;
  const std::string wrapped = serialize_auto_filter(carrier);
  pugi::xml_document doc;
  if (!doc.load_buffer(wrapped.data(), wrapped.size(), pugi::parse_default, pugi::encoding_utf8)) {
    return {};
  }
  return raw_xml(doc.first_child().child("sortState"));
}

/// The model of a table's `<sortState>` text, or nullopt when it has none.
std::optional<SortState> SortStateFromXml(const std::string& xml) {
  const AutoFilter carrier = auto_filter_from_xml("<autoFilter ref=\"A1\">" + xml + "</autoFilter>");
  if (carrier.is_opaque() || !carrier.sort || !carrier.columns.empty()) {
    return std::nullopt;
  }
  return carrier.sort;
}

/// `<extLst>` text for a BrtList14 alt text.
std::string AltTextExtLst(const std::string& alt_text, const std::string& summary) {
  std::string out("<extLst><ext");
  append_xml_attr(out, "uri", kTableAltTextExtUri);
  append_xml_attr(out, "xmlns:x14", kNsX14);
  out.append("><x14:table");
  AppendText(out, "altText", alt_text);
  AppendText(out, "altTextSummary", summary);
  out.append("/></ext></extLst>");
  return out;
}

/// The alt text pair of an `<extLst>` that holds nothing else, else nullopt.
std::optional<std::pair<std::string, std::string>> AltTextFromExtLst(const std::string& xml) {
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size(), pugi::parse_default, pugi::encoding_utf8)) {
    return std::nullopt;
  }
  pugi::xml_node ext = doc.first_child().first_child();
  if (!ext || ext.next_sibling() || std::string_view(ext.attribute("uri").value()) != kTableAltTextExtUri) {
    return std::nullopt;
  }
  pugi::xml_node table = ext.first_child();
  if (!table || table.next_sibling() || table.first_child()) {
    return std::nullopt;
  }
  return std::make_pair(std::string(table.attribute("altText").value()),
                        std::string(table.attribute("altTextSummary").value()));
}

/// Reads the rest of an ACUID block after its BrtACBegin: one BrtUid, then
/// BrtACEnd.
Expected<std::string, Error> ReadAcuid(ByteSpan& cursor) {
  ASSIGN_OR_RETURN(const XlsbRecord uid, read_record(cursor));
  ASSIGN_OR_RETURN(const XlsbRecord end, read_record(cursor));
  if (uid.type != kUid || uid.payload.size != 16U || end.type != kAcEnd) {
    return Unsupported(uid.type);
  }
  return FormatGuid(uid.payload.data);
}

/// Emits an ACUID block for `guid`; nothing when it is not a GUID.
void EmitAcuid(std::vector<std::uint8_t>& out, const std::string* guid) {
  if (guid == nullptr) {
    return;
  }
  std::array<std::uint8_t, kGuidBytes> bytes{};
  if (!ParseGuid(*guid, bytes)) {
    return;
  }
  emit_acuid(out, kAcUidBeginPayload, bytes);
}

// BrtBeginList's fields between its RfX and its names: twelve u32, six of them dxf ids.
constexpr std::size_t kListHeadSize = 48;
// BrtBeginListCol: the header dxf follows the field id and totals function; the three names follow six u32 fields,
// and the header cell style follows the names.
constexpr std::size_t kHeaderDxfOffset = 8;
constexpr std::size_t kNamesOffset = 24;

/// With `identity_only`, stops after the id and names: the checks that make a
/// part model-readable are skipped.
Expected<void, Error> ReadBeginList(ByteSpan payload, TableMetadata* table, bool identity_only = false) {
  ASSIGN_OR_RETURN(const MergeRange rfx, read_rfx(payload));
  if (!in_grid(rfx)) {
    return Corrupt("xlsb BrtBeginList range is inverted or outside the grid");
  }
  if (payload.size < kListHeadSize) {
    return read_out_of_range(4U);
  }
  const std::uint8_t* const p = payload.data;
  payload.data += kListHeadSize;
  payload.size -= kListHeadSize;
  const std::uint32_t lt = load_u32(p);
  const std::uint32_t id = load_u32(p + 4);
  const std::uint32_t crw_header = load_u32(p + 8);
  const std::uint32_t crw_totals = load_u32(p + 12);
  const std::uint32_t flags = load_u32(p + 16);
  std::uint32_t dxfs[6] = {};
  for (std::size_t i = 0; i < std::size(dxfs); ++i) {
    dxfs[i] = load_u32(p + 20 + 4U * i);
  }
  const std::uint32_t conn_id = load_u32(p + 44);
  ASSIGN_OR_RETURN(auto name, read_xlnullablewidestring(payload));
  ASSIGN_OR_RETURN(auto display_name, read_xlnullablewidestring(payload));
  ASSIGN_OR_RETURN(auto comment, read_xlnullablewidestring(payload));
  std::string styles[3];
  for (std::string& style : styles) {
    ASSIGN_OR_RETURN(auto value, read_xlnullablewidestring(payload));
    style = std::move(value);
  }
  if (identity_only) {
    if (!append_a1_rectangle(table->ref, rfx)) {
      table->ref.clear();
    }
    table->id = id;
    table->name = name.empty() ? display_name : std::move(name);
    table->display_name = std::move(display_name);
    return Expected<void, Error>::Ok();
  }
  if ((flags & kSingleCell) != 0U || (lt != kLtRange && lt != kLtXml && lt != kLtExtData)) {
    // Single-cell XML-map tables live in their own part type.
    return Unsupported(kBrtBeginList);
  }
  std::string ref;
  if (!append_a1_rectangle(ref, rfx) || display_name.empty()) {
    return Corrupt("xlsb BrtBeginList has no display name or an unprintable range");
  }
  table->id = id;
  table->ref = std::move(ref);
  table->name = name.empty() ? display_name : std::move(name);
  table->display_name = std::move(display_name);
  table->header_row = crw_header != 0U;
  table->totals_row = crw_totals != 0U;
  // Absent `totalsRowShown` reads as true, so only a cleared bit is spelled.
  table->totals_row_shown = (flags & kShownTotalRow) != 0U ? std::nullopt : std::optional<bool>(false);
  table->insert_row = (flags & kForceInsertToBeVisible) != 0U;
  table->insert_row_shift = (flags & kInsertRowInsCells) != 0U;
  std::string& extra = table->root_extra_attrs;
  AppendText(extra, "comment", comment);
  if (lt == kLtXml) {
    append_xml_attr(extra, "tableType", "xml");
  } else if (lt == kLtExtData) {
    append_xml_attr(extra, "tableType", "queryTable");
  }
  if ((flags & kPublished) != 0U) {
    append_xml_attr(extra, "published", "1");
  }
  for (const std::size_t i : kTableDxfSchemaOrder) {
    append_xml_attr_uint_if(extra, kTableDxfAttrs[i], dxfs[i], kNoDxf);
  }
  for (std::size_t i = 0; i < 3U; ++i) {
    AppendText(extra, kTableStyleAttrs[i], styles[i]);
  }
  if (conn_id != 0U) {
    append_xml_attr_uint(extra, "connectionId", conn_id);
  }
  return Expected<void, Error>::Ok();
}

/// `header_dropped` (when non-null) is set when the column carried a header dxf or header cell style.
Expected<TableColumn, Error> ReadBeginListCol(ByteSpan payload, bool* header_dropped) {
  TableColumn col;
  if (payload.size < kNamesOffset) {
    return read_out_of_range(4U);
  }
  const std::uint8_t* const p = payload.data;
  payload.data += kNamesOffset;
  payload.size -= kNamesOffset;
  const std::uint32_t id = load_u32(p);
  const std::uint32_t ilta = load_u32(p + 4);
  const std::uint32_t header_dxf = load_u32(p + kHeaderDxfOffset);
  const std::uint32_t dxfs[2] = {load_u32(p + 12), load_u32(p + 16)};
  const std::uint32_t qsi_field = load_u32(p + 20);
  ASSIGN_OR_RETURN(auto unique_name, read_xlnullablewidestring(payload));
  ASSIGN_OR_RETURN(auto caption, read_xlnullablewidestring(payload));
  ASSIGN_OR_RETURN(auto total, read_xlnullablewidestring(payload));
  std::string styles[3];
  for (std::string& style : styles) {
    ASSIGN_OR_RETURN(auto value, read_xlnullablewidestring(payload));
    style = std::move(value);
  }
  if (ilta >= std::size(kTotalsFunctions)) {
    return Corrupt("xlsb BrtBeginListCol has an unknown totals function");
  }
  col.id = id;
  col.name = std::move(caption);
  col.totals_label = std::move(total);
  col.totals_function = std::string(kTotalsFunctions[ilta]);
  std::string& extra = col.extra_attrs;
  AppendText(extra, "uniqueName", unique_name);
  if (qsi_field != 0U) {
    append_xml_attr_uint(extra, "queryTableFieldId", qsi_field);
  }
  if (dxfs[0] != kNoDxf) {
    col.data_dxf_id = dxfs[0];
  }
  append_xml_attr_uint_if(extra, kColumnTotalsDxfAttr, dxfs[1], kNoDxf);
  for (std::size_t i = 0; i < std::size(kColumnStyleAttrs); ++i) {
    AppendText(extra, kColumnStyleAttrs[i], styles[i + 1U]);
  }
  if (header_dropped != nullptr) {
    *header_dropped = header_dxf != kNoDxf || !styles[0].empty();
  }
  return col;
}

void ReadStyleClient(ByteSpan payload, TableStyleInfo* info) {
  auto flags = read_u16(payload);
  auto name = read_xlnullablewidestring(payload);
  info->present = true;
  if (flags) {
    info->show_first_column = (flags.value() & kStyleClientFirstColumn) != 0U;
    info->show_last_column = (flags.value() & kStyleClientLastColumn) != 0U;
    info->show_row_stripes = (flags.value() & kStyleClientRowStripes) != 0U;
    info->show_column_stripes = (flags.value() & kStyleClientColumnStripes) != 0U;
  }
  if (name) {
    info->name = std::move(name.value());
  }
}

/// Decodes one ListParsedFormula to formula text without a leading `=`.
Expected<std::string, Error> DecodeListFormula(const std::vector<std::uint8_t>& bytes,
                                               const FeatureFormulaReadContext& ctx,
                                               const std::vector<TableMetadata>* tables) {
  ByteSpan cursor{bytes.data(), bytes.size()};
  ASSIGN_OR_RETURN(const std::uint32_t cce, read_u32(cursor));
  ByteSpan rgce;
  if (cce == 0U || !take_span(cursor, cce, &rgce)) {
    return Corrupt("xlsb table formula rgce is empty or truncated");
  }
  ASSIGN_OR_RETURN(const std::uint32_t cb, read_u32(cursor));
  ByteSpan rgcb;
  if (!take_span(cursor, cb, &rgcb)) {
    return Corrupt("xlsb table formula rgcb is truncated");
  }
  Arena arena(kDefaultArenaChunkBytes, kMaxLoadArenaBytes);
  ASSIGN_OR_RETURN(parser::AstNode * ast,
                   decode_ptgs(rgce, rgcb, arena, ctx.sheet_names, ctx.name_table, ctx.sheet_ranges, ctx.external_books,
                               static_cast<std::int32_t>(ctx.sheet_index), std::nullopt, nullptr, tables));
  return parser::format_formula(*ast);
}

/// Encodes `text` as a ListParsedFormula, or nullopt when it cannot be.
std::optional<std::vector<std::uint8_t>> EncodeListFormula(const std::string& text,
                                                           const FeatureFormulaWriteContext& ctx) {
  Arena arena;
  parser::Parser parser(text, arena);
  parser::AstNode* root = parser.parse();
  if (root == nullptr || !parser.errors().empty()) {
    return std::nullopt;
  }
  auto encoded = encode_ptgs(*root, ctx.sheet_names, ctx.sheet_ranges, ctx.name_table, PtgRootClass::kValue, ctx.host);
  if (!encoded || encoded.value().rgce.empty()) {
    return std::nullopt;
  }
  std::vector<std::uint8_t> out;
  emit_u8(out, 0U);
  emit_u32(out, static_cast<std::uint32_t>(encoded.value().rgce.size()));
  out.insert(out.end(), encoded.value().rgce.begin(), encoded.value().rgce.end());
  emit_u32(out, static_cast<std::uint32_t>(encoded.value().rgcb.size()));
  out.insert(out.end(), encoded.value().rgcb.begin(), encoded.value().rgcb.end());
  return out;
}

std::uint32_t IltaFor(const std::string& function) {
  for (std::uint32_t i = 0; i < std::size(kTotalsFunctions); ++i) {
    if (kTotalsFunctions[i] == function) {
      return i;
    }
  }
  return 0U;
}

/// The cell-style attribute `name`, or nothing when it names no cell style of the saved file.
std::optional<std::string_view> SavedStyleAttr(const Attrs& attrs, std::string_view name,
                                               const CellStyleSavePlan& style_plan) {
  const std::optional<std::string_view> value = NullableAttr(attrs, name);
  if (value && !saved_file_names_cell_style(style_plan, *value)) {
    return std::nullopt;
  }
  return value;
}

/// Returns 1 when a connectionId on a non-XML table is dropped, else 0.
std::uint32_t EmitBeginList(std::vector<std::uint8_t>& out, const TableMetadata& table, const MergeRange& rfx,
                            std::uint32_t id, const CellStyleSavePlan& style_plan) {
  const Attrs attrs = ParseAttrs(table.root_extra_attrs);
  const std::string* type = FindAttr(attrs, "tableType");
  std::uint32_t lt = kLtRange;
  if (type != nullptr && *type == "xml") {
    lt = kLtXml;
  } else if (type != nullptr && *type == "queryTable") {
    lt = kLtExtData;
  }
  std::uint32_t flags = 0;
  flags |= table.totals_row_shown.value_or(true) ? kShownTotalRow : 0U;
  flags |= table.insert_row ? kForceInsertToBeVisible : 0U;
  flags |= table.insert_row_shift ? kInsertRowInsCells : 0U;
  flags |= BoolAttr(attrs, "published") ? kPublished : 0U;
  std::vector<std::uint8_t> payload;
  emit_rfx(payload, rfx);
  emit_u32(payload, lt);
  emit_u32(payload, id);
  emit_u32(payload, table.header_row ? 1U : 0U);
  emit_u32(payload, table.totals_row ? 1U : 0U);
  emit_u32(payload, flags);
  for (const std::string_view name : kTableDxfAttrs) {
    emit_u32(payload, DxfAttr(attrs, name));
  }
  // dwConnID must be zero except on an XML table.
  const std::uint32_t conn_id = DxfAttr(attrs, "connectionId");
  const bool conn_written = lt == kLtXml && conn_id != kNoDxf;
  emit_u32(payload, conn_written ? conn_id : 0U);
  // Excel writes the programmatic name even when it equals the display name.
  emit_xlnullablewidestring(payload, std::string_view(table.name.empty() ? table.display_name : table.name));
  emit_xlnullablewidestring(payload, std::string_view(table.display_name));
  const std::string* comment = FindAttr(attrs, "comment");
  emit_xlnullablewidestring(payload, std::string_view(comment != nullptr ? *comment : std::string()));
  for (const std::string_view name : kTableStyleAttrs) {
    emit_xlnullablewidestring(payload, SavedStyleAttr(attrs, name, style_plan));
  }
  emit_record(out, kBrtBeginList, payload);
  return conn_id != kNoDxf && !conn_written ? 1U : 0U;
}

std::uint32_t EmitListCol(std::vector<std::uint8_t>& out, const TableColumn& col, const FeatureFormulaWriteContext& ctx,
                          const CellStyleSavePlan& style_plan) {
  const Attrs attrs = ParseAttrs(col.extra_attrs);
  EmitAcuid(out, FindAttr(attrs, "xr3:uid"));
  const std::uint32_t ilta = IltaFor(col.totals_function);
  std::uint32_t lost = (!col.totals_function.empty() && ilta == 0U && col.totals_function != "none") ? 1U : 0U;
  // A custom total has no label slot, and only a custom total writes its formula.
  lost += !col.totals_label.empty() && ilta == kIltaCustom ? 1U : 0U;
  lost += !col.totals_row_formula.empty() && ilta != kIltaCustom ? 1U : 0U;
  std::vector<std::uint8_t> payload;
  emit_u32(payload, col.id);
  emit_u32(payload, ilta);
  emit_u32(payload, kNoDxf);
  emit_u32(payload, col.data_dxf_id.value_or(kNoDxf));
  emit_u32(payload, DxfAttr(attrs, kColumnTotalsDxfAttr));
  const std::uint32_t qsi = DxfAttr(attrs, "queryTableFieldId");
  emit_u32(payload, qsi == kNoDxf ? 0U : qsi);
  emit_xlnullablewidestring(payload, NullableAttr(attrs, "uniqueName"));
  emit_xlnullablewidestring(payload, std::string_view(col.name));
  emit_xlnullablewidestring(payload, col.totals_label.empty() || ilta == kIltaCustom
                                         ? std::nullopt
                                         : std::optional<std::string_view>(col.totals_label));
  emit_xlnullablewidestring(payload, std::nullopt);
  for (const std::string_view name : kColumnStyleAttrs) {
    emit_xlnullablewidestring(payload, SavedStyleAttr(attrs, name, style_plan));
  }
  emit_record(out, kBrtBeginListCol, payload);
  // EncodeListFormula writes the plain form only; an array formula is lost, not downgraded.
  if (!col.calculated_column_formula.empty()) {
    if (col.calculated_column_formula_array) {
      ++lost;
    } else if (auto bytes = EncodeListFormula(col.calculated_column_formula, ctx)) {
      emit_record(out, kBrtListCCFmla, *bytes);
    } else {
      ++lost;
    }
  }
  if (writes_totals_row_formula(col)) {
    if (col.totals_row_formula_array) {
      ++lost;
    } else if (auto bytes = EncodeListFormula(col.totals_row_formula, ctx)) {
      emit_record(out, kBrtListTrFmla, *bytes);
    } else {
      ++lost;
    }
  }
  lost += col.trailing_children_xml.empty() ? 0U : 1U;
  emit_empty_record(out, kBrtEndListCol);
  return lost;
}

void EmitStyleClient(std::vector<std::uint8_t>& out, const TableStyleInfo& info) {
  std::vector<std::uint8_t> payload;
  std::uint16_t flags = 0;
  flags |= info.show_first_column ? kStyleClientFirstColumn : 0U;
  flags |= info.show_last_column ? kStyleClientLastColumn : 0U;
  flags |= info.show_row_stripes ? kStyleClientRowStripes : 0U;
  flags |= info.show_column_stripes ? kStyleClientColumnStripes : 0U;
  emit_u16(payload, flags);
  emit_xlnullablewidestring(payload, info.name.empty() ? std::nullopt : std::optional<std::string_view>(info.name));
  emit_record(out, kTableStyleClient, payload);
}

}  // namespace

namespace detail {

/// `bytes` re-framed with every BrtBeginListCol's header dxf and header cell style cleared, each cleared column
/// counted in `*cleared`. Empty when the part does not frame whole or a column record is too short to hold the
/// slots, so they cannot be located.
std::optional<std::vector<std::uint8_t>> ClearColumnHeaders(const std::vector<std::uint8_t>& bytes,
                                                            std::uint32_t* cleared) {
  const std::vector<FramedRecord> recs = split_records(bytes);
  if (recs.empty() && !bytes.empty()) {
    return std::nullopt;
  }
  std::vector<std::uint8_t> out;
  out.reserve(bytes.size());
  for (const FramedRecord& rec : recs) {
    if (rec.type != kBrtBeginListCol) {
      append_record(out, bytes, rec);
      continue;
    }
    if (rec.payload.size < kNamesOffset) {
      return std::nullopt;
    }
    ByteSpan dxf_cursor{rec.payload.data + kHeaderDxfOffset, 4U};
    const auto header_dxf = read_u32(dxf_cursor);
    ByteSpan cursor{rec.payload.data + kNamesOffset, rec.payload.size - kNamesOffset};
    for (int i = 0; i < 3; ++i) {
      if (!read_xlnullablewidestring(cursor)) {
        return std::nullopt;
      }
    }
    const std::size_t style_begin = rec.payload.size - cursor.size;
    const auto header_style = read_xlnullablewidestring(cursor);
    if (!header_dxf || !header_style) {
      return std::nullopt;
    }
    if (header_dxf.value() == kNoDxf && header_style.value().empty()) {
      append_record(out, bytes, rec);
      continue;
    }
    const std::size_t style_end = rec.payload.size - cursor.size;
    const std::uint8_t* data = rec.payload.data;
    std::vector<std::uint8_t> payload(data, data + kHeaderDxfOffset);
    emit_u32(payload, kNoDxf);
    payload.insert(payload.end(), data + kHeaderDxfOffset + 4U, data + style_begin);
    emit_xlnullablewidestring(payload, std::nullopt);
    payload.insert(payload.end(), data + style_end, data + rec.payload.size);
    emit_record(out, kBrtBeginListCol, payload);
    ++*cleared;
  }
  return out;
}

/// Id, names and column captions of a table part, read without the checks that
/// make it model-readable. Empty when the list record cannot be read.
std::optional<TableMetadata> ReadRetainedIdentity(const std::vector<std::uint8_t>& bytes, TableFormulaCells* cells) {
  std::optional<TableMetadata> head;
  for (const FramedRecord& rec : split_records(bytes)) {
    if (rec.type == kBrtBeginList && !head) {
      TableMetadata table;
      if (!ReadBeginList(rec.payload, &table, /*identity_only=*/true)) {
        return std::nullopt;
      }
      head = std::move(table);
    } else if (rec.type == kBrtBeginListCol && head) {
      auto col = ReadBeginListCol(rec.payload, nullptr);
      head->columns.push_back(col ? std::move(col.value()) : TableColumn{});
    } else if (cells != nullptr && (rec.type == kBrtListCCFmla || rec.type == kBrtListTrFmla)) {
      CollectFormulaCells(rec.payload, *cells);
    }
  }
  return head;
}

}  // namespace detail

bool writes_totals_row_formula(const TableColumn& col) {
  return IltaFor(col.totals_function) == kIltaCustom && !col.totals_row_formula.empty();
}

void ForEachWrittenTableFormula(const Workbook& wb, TableFormulaVisit visit, void* ctx) {
  for (const TableMetadata& table : wb.tables()) {
    for (const TableColumn& column : table.columns) {
      if (!column.calculated_column_formula.empty()) {
        visit(ctx, std::string_view(column.calculated_column_formula), table.sheet_index);
      }
      if (writes_totals_row_formula(column)) {
        visit(ctx, std::string_view(column.totals_row_formula), table.sheet_index);
      }
    }
  }
}

Expected<TableMetadata, Error> read_table_bin(ByteSpan part, std::size_t sheet_index, TableFormulaBytes* formulas,
                                              ReadDiagnostics* diagnostics) {
  TableMetadata table;
  table.sheet_index = sheet_index;
  bool begun = false;
  bool ended = false;
  bool style_seen = false;
  std::optional<std::uint32_t> declared_columns;
  bool in_columns = false;
  bool in_column = false;
  bool in_frt = false;
  // The ACUID uid of the record that follows, and whether any was seen.
  std::optional<std::string> uid;
  std::optional<std::string> root_uid;
  bool any_uid = false;
  while (part.size > 0U) {
    ASSIGN_OR_RETURN(const XlsbRecord rec, read_record(part));
    if (ended) {
      return Unsupported(rec.type);
    }
    if (rec.type == kAcBegin && !uid && !in_frt) {
      ASSIGN_OR_RETURN(auto text, ReadAcuid(part));
      uid = std::move(text);
      any_uid = true;
      continue;
    }
    if (uid && rec.type != kBrtBeginList && rec.type != kBeginAFilter && rec.type != kBrtBeginListCol) {
      return Unsupported(kAcBegin);
    }
    if (!begun) {
      if (rec.type != kBrtBeginList) {
        return Unsupported(rec.type);
      }
      RETURN_IF_ERROR(ReadBeginList(rec.payload, &table));
      root_uid = std::move(uid);
      uid.reset();
      begun = true;
      continue;
    }
    if (in_frt) {
      if (rec.type == kBrtList14) {
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(const std::uint32_t frt_header, read_u32(payload));
        ASSIGN_OR_RETURN(auto alt_text, read_xlnullablewidestring(payload));
        ASSIGN_OR_RETURN(auto summary, read_xlnullablewidestring(payload));
        if (frt_header != 0U || !table.ext_lst_xml.empty()) {
          return Unsupported(rec.type);
        }
        table.ext_lst_xml = AltTextExtLst(alt_text, summary);
      } else if (rec.type == kFrtEnd) {
        in_frt = false;
      } else {
        return Unsupported(rec.type);
      }
      continue;
    }
    switch (rec.type) {
      case kBeginAFilter: {
        if (declared_columns || !table.auto_filter_xml.empty()) {
          return Corrupt("xlsb table AutoFilter is out of place");
        }
        ASSIGN_OR_RETURN(AutoFilter filter, read_auto_filter_block(part, rec.payload));
        // Excel nests the sort inside the AutoFilter; the model keeps a
        // table's `<sortState>` beside it, as `.xlsx` does.
        if (filter.sort) {
          table.sort_state_xml = SortStateXml(*filter.sort);
          filter.sort.reset();
        }
        if (uid) {
          filter.extra_attrs.insert(filter.extra_attrs.begin(), {"xr:uid", std::move(*uid)});
          uid.reset();
        }
        table.auto_filter_xml.set(std::move(filter));
        break;
      }
      case kBrtBeginSortState: {
        if (declared_columns || !table.sort_state_xml.empty()) {
          return Corrupt("xlsb table sort state is out of place");
        }
        ASSIGN_OR_RETURN(SortState sort, read_sort_state_block(part, rec.payload));
        table.sort_state_xml = SortStateXml(sort);
        break;
      }
      case kBrtBeginListCols: {
        if (declared_columns) {
          return Corrupt("xlsb table declares its columns twice");
        }
        ByteSpan payload = rec.payload;
        ASSIGN_OR_RETURN(const std::uint32_t count, read_u32(payload));
        declared_columns = count;
        in_columns = true;
        break;
      }
      case kBrtBeginListCol: {
        if (!in_columns || in_column) {
          return Corrupt("xlsb table column outside its collection");
        }
        bool header_dropped = false;
        ASSIGN_OR_RETURN(TableColumn col, ReadBeginListCol(rec.payload, &header_dropped));
        if (header_dropped) {
          StructuredLog("io.table.column_header.skip").field("column", std::string_view(col.name)).warn();
          if (diagnostics != nullptr) {
            ++diagnostics->skipped_feature_count;
          }
        }
        if (uid) {
          std::string attrs;
          append_xml_attr(attrs, "xr3:uid", *uid);
          col.extra_attrs.insert(0, attrs);
          uid.reset();
        }
        table.columns.push_back(std::move(col));
        formulas->calculated.emplace_back();
        formulas->totals.emplace_back();
        in_column = true;
        break;
      }
      case kBrtListCCFmla: {
        if (!in_column || !formulas->calculated.back().empty()) {
          return Corrupt("xlsb calculated column formula outside a column");
        }
        ASSIGN_OR_RETURN(auto bytes, ReadFormulaBytes(rec.payload));
        formulas->calculated.back() = std::move(bytes);
        break;
      }
      case kBrtListTrFmla: {
        if (!in_column || !formulas->totals.back().empty()) {
          return Corrupt("xlsb totals row formula outside a column");
        }
        ASSIGN_OR_RETURN(auto bytes, ReadFormulaBytes(rec.payload));
        formulas->totals.back() = std::move(bytes);
        break;
      }
      case kBrtEndListCol:
        if (!in_column) {
          return Corrupt("xlsb table column end without a start");
        }
        in_column = false;
        break;
      case kBrtEndListCols:
        if (!in_columns || in_column) {
          return Corrupt("xlsb table column collection end out of place");
        }
        in_columns = false;
        break;
      case kTableStyleClient:
        if (!declared_columns || in_columns || style_seen) {
          return Corrupt("xlsb table style is out of place");
        }
        ReadStyleClient(rec.payload, &table.style_info);
        style_seen = true;
        break;
      case kFrtBegin:
        if (!style_seen) {
          return Unsupported(rec.type);
        }
        in_frt = true;
        break;
      case kBrtEndList:
        ended = true;
        break;
      default:
        return Unsupported(rec.type);
    }
  }
  if (!ended || !style_seen || !declared_columns || *declared_columns != table.columns.size() ||
      table.columns.empty()) {
    return Corrupt("xlsb table part is incomplete or its column count disagrees");
  }
  if (any_uid) {
    // The namespaces Excel declares on a table root that carries uids.
    std::string prefix;
    append_xml_attr(prefix, "xmlns:mc", kNsMarkupCompat);
    append_xml_attr(prefix, "mc:Ignorable", "xr xr3");
    append_xml_attr(prefix, "xmlns:xr", kNsXr);
    append_xml_attr(prefix, "xmlns:xr3", kXr3Namespace);
    if (root_uid) {
      append_xml_attr(prefix, "xr:uid", *root_uid);
    }
    table.root_extra_attrs.insert(0, prefix);
  }
  return table;
}

Expected<void, Error> decode_table_formulas(TableMetadata& table, const TableFormulaBytes& formulas,
                                            const FeatureFormulaReadContext& ctx,
                                            const std::vector<TableMetadata>* tables) {
  for (std::size_t i = 0; i < table.columns.size() && i < formulas.calculated.size(); ++i) {
    if (!formulas.calculated[i].empty()) {
      ASSIGN_OR_RETURN(auto text, DecodeListFormula(formulas.calculated[i], ctx, tables));
      table.columns[i].calculated_column_formula = std::move(text);
    }
    if (i < formulas.totals.size() && !formulas.totals[i].empty()) {
      ASSIGN_OR_RETURN(auto text, DecodeListFormula(formulas.totals[i], ctx, tables));
      table.columns[i].totals_row_formula = std::move(text);
    }
  }
  return Expected<void, Error>::Ok();
}

std::vector<std::uint8_t> write_table_bin(const TableMetadata& table, std::uint32_t id,
                                          const FeatureFormulaWriteContext& ctx, const CellStyleSavePlan& style_plan,
                                          std::uint32_t* lost) {
  std::vector<std::uint8_t> out;
  const std::optional<MergeRange> rfx = parse_a1_rectangle(table.ref);
  if (!rfx || table.columns.empty() || table.display_name.empty()) {
    ++*lost;
    return out;
  }
  EmitAcuid(out, FindAttr(ParseAttrs(table.root_extra_attrs), "xr:uid"));
  *lost += EmitBeginList(out, table, *rfx, id, style_plan);
  std::optional<SortState> sort;
  if (!table.sort_state_xml.empty()) {
    sort = SortStateFromXml(table.sort_state_xml);
    *lost += sort ? 0U : 1U;
  }
  if (const AutoFilter* filter = table.auto_filter_xml.get(); filter != nullptr && !filter->is_opaque()) {
    AutoFilter written = *filter;
    if (sort) {
      written.sort = std::move(sort);
      sort.reset();
    }
    for (const auto& [name, value] : written.extra_attrs) {
      if (name == "xr:uid") {
        EmitAcuid(out, &value);
      }
    }
    *lost += emit_auto_filter_block(out, written);
  } else if (filter != nullptr) {
    ++*lost;
  }
  if (sort) {
    *lost += emit_sort_state_block(out, *sort);
  }
  std::vector<std::uint8_t> payload;
  emit_u32(payload, static_cast<std::uint32_t>(table.columns.size()));
  emit_record(out, kBrtBeginListCols, payload);
  for (const TableColumn& col : table.columns) {
    *lost += EmitListCol(out, col, ctx, style_plan);
  }
  emit_empty_record(out, kBrtEndListCols);
  EmitStyleClient(out, table.style_info);
  if (!table.ext_lst_xml.empty()) {
    if (auto alt = AltTextFromExtLst(table.ext_lst_xml)) {
      emit_frt_begin(out, kFrtVersionWord);
      payload.clear();
      emit_u32(payload, 0U);
      emit_xlnullablewidestring(payload, std::string_view(alt->first));
      emit_xlnullablewidestring(payload, std::string_view(alt->second));
      emit_record(out, kBrtList14, payload);
      emit_empty_record(out, kFrtEnd);
    } else {
      ++*lost;
    }
  }
  emit_empty_record(out, kBrtEndList);
  return out;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
