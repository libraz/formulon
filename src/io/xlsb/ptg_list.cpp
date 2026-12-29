#include "io/xlsb/ptg_list.h"

#include <algorithm>
#include <string>
#include <string_view>
#include <unordered_set>

#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "parser/structured_ref_payload.h"
#include "sheet_name.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::size_t kPtgListSize = 14;

// PtgRowType ([MS-XLSB] 2.5.98.73).
constexpr std::uint8_t kRowsData = 0x00;
constexpr std::uint8_t kRowsAll = 0x01;
constexpr std::uint8_t kRowsHeaders = 0x02;
constexpr std::uint8_t kRowsData2 = 0x04;
constexpr std::uint8_t kRowsDataHeaders = 0x06;
constexpr std::uint8_t kRowsTotals = 0x08;
constexpr std::uint8_t kRowsDataTotals = 0x0C;
constexpr std::uint8_t kRowsCurrent = 0x10;

// PtgList flags: columns (bits 0-1), rowType (2-6), the two space bits (7-8), an unused bit (9, written clear,
// ignored on read), type (10-11), invalid (12) and nonresident (13).
constexpr std::uint16_t kColumnsMask = 0x0003U;
constexpr unsigned kRowTypeShift = 2U;
constexpr std::uint16_t kRowTypeMask = 0x1FU;
constexpr unsigned kTypeShift = 10U;
constexpr std::uint16_t kInvalidBit = 0x1000U;
constexpr std::uint16_t kNonresidentBit = 0x2000U;

Error Unsupported(const std::string& message) {
  return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg, message, "context=xlsb_ptg_list");
}

/// A column name with the structured-reference escape (`'`) before each of
/// the characters the bracket syntax reserves.
std::string EscapeColumn(std::string_view name) {
  std::string out;
  out.reserve(name.size());
  for (const char c : name) {
    if (c == '[' || c == ']' || c == '#' || c == '\'') {
      out.push_back('\'');
    }
    out.push_back(c);
  }
  return out;
}

const char* SelectorText(std::uint8_t row_type) {
  switch (row_type) {
    case kRowsAll:
      return "#All";
    case kRowsHeaders:
      return "#Headers";
    case kRowsTotals:
      return "#Totals";
    case kRowsCurrent:
      return "#This Row";
    default:
      return nullptr;
  }
}

const TableMetadata* FindTable(const std::vector<TableMetadata>* tables, std::string_view name, std::size_t* index) {
  if (tables == nullptr) {
    return nullptr;
  }
  const std::size_t found = sheet_names::resolve_table(*tables, name);
  if (found == sheet_names::kNotFound) {
    return nullptr;
  }
  *index = found;
  return &(*tables)[found];
}

const XlsbRetainedTable* FindRetainedTable(const SheetRangeTable& ranges, std::string_view name) {
  const std::size_t found = sheet_names::resolve_table(ranges.retained_tables, name);
  return found == sheet_names::kNotFound ? nullptr : &ranges.retained_tables[found];
}

/// The local row type of `selectors`; Excel stores an explicit `#Data`, with or without a column, as row type 4.
std::optional<std::uint8_t> RowTypeFor(std::uint8_t selectors) {
  using Spec = parser::StructuredRefSpecifiers;
  switch (selectors) {
    case 0:
      return kRowsData;
    case Spec::kData:
      return kRowsData2;
    case Spec::kAll:
      return kRowsAll;
    case Spec::kHeaders:
      return kRowsHeaders;
    case Spec::kHeaders | Spec::kData:
      return kRowsDataHeaders;
    case Spec::kTotals:
      return kRowsTotals;
    case Spec::kData | Spec::kTotals:
      return kRowsDataTotals;
    case Spec::kThisRow:
      return kRowsCurrent;
    default:
      return std::nullopt;
  }
}

/// The PtgList data type (flag bits 10-11) of Ptg class `cls`.
std::uint16_t ListType(std::uint8_t cls) {
  return cls == 0x20U ? 0U : cls == 0x60U ? 2U : 1U;
}

/// A nonresident PtgList's listIndex: the table is named in the rgcb instead.
constexpr std::uint32_t kExternalListIndex = 0xFFFFFFFFU;
/// Flag bit 9, which Excel sets on a nonresident `#This Row` reference.
constexpr std::uint16_t kExternalThisRowBit = 0x0200U;
/// The columns field of an external column range; one column or none leaves it 0.
constexpr std::uint16_t kExternalRangeColumns = 2U;
/// The rgcb word before each column name of an external reference.
constexpr std::uint16_t kExternalColumnKind = 2U;

/// An external table reference as its PtgList and rgcb spell it: a row type and no, one or two (a range's ends)
/// unescaped column names.
struct ExternalListShape {
  std::uint8_t row_type = kRowsData;
  std::vector<std::string> columns;
};

/// The specifier set a nonresident row type stands for: `Tbl[col]` (no specifier) is row type 0 and an explicit
/// `#Data` row type 4.
std::optional<std::uint8_t> ExternalSpecifiers(std::uint8_t row_type) {
  using Spec = parser::StructuredRefSpecifiers;
  switch (row_type) {
    case kRowsData:
      return 0U;
    case kRowsAll:
      return Spec::kAll;
    case kRowsHeaders:
      return Spec::kHeaders;
    case kRowsData2:
      return Spec::kData;
    case kRowsDataHeaders:
      return Spec::kHeaders | Spec::kData;
    case kRowsTotals:
      return Spec::kTotals;
    case kRowsDataTotals:
      return Spec::kData | Spec::kTotals;
    case kRowsCurrent:
      return Spec::kThisRow;
    default:
      return std::nullopt;
  }
}

/// Whether `columns` names suit row type `row_type`: no specifier needs a column, `#This Row` exactly one, and a
/// totals row none (its column forms have no measured bytes).
bool ExternalColumnsFit(std::uint8_t row_type, std::size_t columns) {
  if (row_type == kRowsData) {
    return columns != 0U;
  }
  if (row_type == kRowsTotals || row_type == kRowsDataTotals) {
    return columns == 0U;
  }
  return row_type != kRowsCurrent || columns == 1U;
}

std::optional<ExternalListShape> ExternalShape(std::string_view structured) {
  const auto payload = parser::parse_structured_ref_payload_text(structured);
  if (!payload) {
    return std::nullopt;
  }
  for (const std::uint8_t row_type :
       {kRowsData, kRowsAll, kRowsHeaders, kRowsData2, kRowsDataHeaders, kRowsTotals, kRowsDataTotals, kRowsCurrent}) {
    if (ExternalSpecifiers(row_type) != payload->specifiers) {
      continue;
    }
    if (!ExternalColumnsFit(row_type, payload->columns.size()) ||
        std::any_of(payload->columns.begin(), payload->columns.end(),
                    [](const std::string& column) { return column.empty(); })) {
      return std::nullopt;
    }
    return ExternalListShape{row_type, payload->columns};
  }
  return std::nullopt;
}

/// Reads an rgcb name: a u16 count of UTF-16 code units, then the units.
Expected<std::string, Error> ReadExtraName(ByteSpan& extra) {
  ASSIGN_OR_RETURN(const std::uint16_t units, read_u16(extra));
  std::string out;
  if (!read_utf16_units(extra, units, &out)) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "PtgList table name truncated",
                      "context=xlsb_ptg_list");
  }
  return out;
}

Expected<void, Error> EmitExtraName(std::vector<std::uint8_t>& extra, std::string_view name) {
  const std::size_t count_at = extra.size();
  emit_u16(extra, 0U);
  const std::size_t units = emit_utf16_units(extra, name);
  if (units > 0xFFFFU) {
    return Unsupported("external table or column name is too long");
  }
  store_u16(extra.data() + count_at, static_cast<std::uint16_t>(units));
  return Expected<void, Error>::Ok();
}

struct PtgListHead {
  std::uint16_t flags;
  std::uint32_t list_index;
  std::uint16_t col_first;
  std::uint16_t col_last;
};

// The fixed PtgList operand: two reserved bytes, ixti, flags, listIndex, colFirst and colLast. The ixti is not kept: a
// table of this book needs none, and an external one's names the link's file-stem sheet entry, which the formula text
// does not spell.
Expected<PtgListHead, Error> ReadPtgListHead(ByteSpan& cursor) {
  if (cursor.size < kPtgListSize) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "PtgList payload truncated", "context=xlsb_ptg_list");
  }
  const std::uint8_t* p = cursor.data;
  cursor.data += kPtgListSize;
  cursor.size -= kPtgListSize;
  return PtgListHead{load_u16(p + 4), load_u32(p + 6), load_u16(p + 10), load_u16(p + 12)};
}

std::optional<std::uint16_t> ColumnIndex(const TableMetadata& table, const std::string& name) {
  const std::size_t found = sheet_names::resolve_named(table.columns, name);
  if (found == sheet_names::kNotFound) {
    return std::nullopt;
  }
  return static_cast<std::uint16_t>(found);
}

}  // namespace

bool structured_ref_is_single_cell(const parser::AstNode& node) {
  if (node.as_structured_ref_modifier() == parser::StructuredRefModifier::At) {
    return true;
  }
  return node.as_structured_ref_modifier() == parser::StructuredRefModifier::None &&
         structured_payload_is_single_cell(node.as_structured_ref_column());
}

bool structured_payload_is_single_cell(std::string_view structured) {
  using Spec = parser::StructuredRefSpecifiers;
  const auto payload = parser::parse_structured_ref_payload_text(structured);
  if (!payload || payload->columns.size() != 1U) {
    return false;
  }
  return payload->specifiers == Spec::kThisRow || payload->specifiers == Spec::kHeaders ||
         payload->specifiers == Spec::kTotals;
}

Expected<parser::AstNode*, Error> decode_ptg_list(ByteSpan& cursor, Arena& arena,
                                                  const std::vector<TableMetadata>* tables) {
  ASSIGN_OR_RETURN(const PtgListHead head, ReadPtgListHead(cursor));
  const std::uint16_t flags = head.flags;
  const std::uint32_t list_index = head.list_index;
  const std::uint16_t col_first = head.col_first;
  const std::uint16_t col_last = head.col_last;
  if ((flags & (kInvalidBit | kNonresidentBit)) != 0U) {
    return Unsupported("PtgList is invalid or names another workbook's table");
  }
  // A table read from the file carries the id its PtgLists name.
  const TableMetadata* table = nullptr;
  if (tables != nullptr) {
    for (const TableMetadata& candidate : *tables) {
      if (candidate.id == list_index) {
        table = &candidate;
        break;
      }
    }
  }
  if (table == nullptr) {
    return Unsupported("PtgList names no table of this workbook: " + std::to_string(list_index));
  }
  const std::uint16_t columns = flags & kColumnsMask;
  const std::uint8_t row_type = static_cast<std::uint8_t>((flags >> kRowTypeShift) & kRowTypeMask);
  if (columns == 3U || (columns != 0U && (col_first > col_last || col_last >= table->columns.size()))) {
    return Unsupported("PtgList column slice is outside its table");
  }
  std::vector<std::string> specs;
  switch (row_type) {
    case kRowsData:
      break;
    case kRowsData2:
      specs = {"#Data"};
      break;
    case kRowsDataHeaders:
      specs = {"#Headers", "#Data"};
      break;
    case kRowsDataTotals:
      specs = {"#Data", "#Totals"};
      break;
    default:
      if (const char* text = SelectorText(row_type); text != nullptr) {
        specs = {text};
        break;
      }
      return Unsupported("PtgList has an unknown row type");
  }
  std::string cols;
  if (columns == 1U || (columns == 2U && col_first == col_last)) {
    cols = "[" + EscapeColumn(table->columns[col_first].name) + "]";
  } else if (columns == 2U) {
    cols =
        "[" + EscapeColumn(table->columns[col_first].name) + "]:[" + EscapeColumn(table->columns[col_last].name) + "]";
  }
  std::string payload;
  if (specs.empty()) {
    // `Table1[Col]` spells a lone column without its brackets unless its name would read back as another reference.
    payload = columns == 1U || (columns == 2U && col_first == col_last)
                  ? parser::stored_payload(parser::StructuredRefPayload{0U, {table->columns[col_first].name}})
                  : cols;
  } else if (specs.size() == 1U && cols.empty()) {
    payload = specs.front();
  } else {
    for (const std::string& spec : specs) {
      payload.append(payload.empty() ? "[" : ",[").append(spec).append("]");
    }
    if (!cols.empty()) {
      payload.append(",").append(cols);
    }
  }
  parser::AstNode* node =
      parser::make_structured_ref(arena, table->display_name, payload, parser::StructuredRefModifier::None);
  if (node == nullptr) {
    return make_error(FormulonErrorCode::kOutOfMemory, "arena exhausted (PtgList)", "context=xlsb_ptg_list");
  }
  return node;
}

bool ptg_list_is_nonresident(const ByteSpan& cursor) {
  return cursor.size >= 6U && (load_u16(cursor.data + 4) & kNonresidentBit) != 0U;
}

Expected<parser::AstNode*, Error> decode_external_ptg_list(ByteSpan& cursor, ByteSpan& extra, std::uint32_t book,
                                                           Arena& arena) {
  ASSIGN_OR_RETURN(const PtgListHead head, ReadPtgListHead(cursor));
  const std::uint16_t flags = head.flags;
  const std::uint8_t row_type = static_cast<std::uint8_t>((flags >> kRowTypeShift) & kRowTypeMask);
  const std::optional<std::uint8_t> specifiers = ExternalSpecifiers(row_type);
  const std::uint16_t column_bits = flags & kColumnsMask;
  if ((flags & kInvalidBit) != 0U || (column_bits != 0U && column_bits != kExternalRangeColumns) ||
      head.list_index != kExternalListIndex || head.col_first != 0U || head.col_last != 0U || !specifiers) {
    return Unsupported("external PtgList has no readable form");
  }
  ASSIGN_OR_RETURN(const std::uint8_t has_columns, read_u8(extra));
  ASSIGN_OR_RETURN(const std::uint16_t extra_row_type, read_u16(extra));
  ASSIGN_OR_RETURN(std::string table, ReadExtraName(extra));
  if (extra_row_type != row_type || has_columns > 1U || table.empty()) {
    return Unsupported("external PtgList names have no readable form");
  }
  parser::StructuredRefPayload payload;
  payload.specifiers = *specifiers;
  if (has_columns != 0U) {
    ASSIGN_OR_RETURN(const std::uint16_t lead, read_u16(extra));
    ASSIGN_OR_RETURN(const std::uint8_t count, read_u8(extra));
    if (lead != 0U || count == 0U || count > 2U) {
      return Unsupported("external PtgList columns have no readable form");
    }
    for (std::uint8_t i = 0; i < count; ++i) {
      ASSIGN_OR_RETURN(const std::uint8_t more, read_u8(extra));
      ASSIGN_OR_RETURN(const std::uint16_t kind, read_u16(extra));
      ASSIGN_OR_RETURN(std::string column, ReadExtraName(extra));
      if (more != (i + 1U < count ? 1U : 0U) || kind != kExternalColumnKind || column.empty()) {
        return Unsupported("external PtgList column has no readable form");
      }
      payload.columns.push_back(std::move(column));
    }
  }
  if (!ExternalColumnsFit(row_type, payload.columns.size()) ||
      (column_bits == kExternalRangeColumns) != (payload.columns.size() == 2U)) {
    return Unsupported("external PtgList columns do not fit its row type");
  }
  const std::string text = parser::stored_payload(payload);
  parser::AstNode* node = parser::make_external_structured_ref(arena, {}, std::to_string(book), {}, table, text);
  if (node == nullptr) {
    return make_error(FormulonErrorCode::kOutOfMemory, "arena exhausted (PtgList)", "context=xlsb_ptg_list");
  }
  return node;
}

bool external_ptg_list_encodable(const parser::AstNode& node) {
  return ExternalShape(node.as_external_ref_structured()).has_value();
}

Expected<void, Error> encode_external_ptg_list(std::vector<std::uint8_t>& out, std::vector<std::uint8_t>& extra,
                                               const parser::AstNode& node, std::uint8_t cls, std::uint16_t ixti) {
  const std::optional<ExternalListShape> shape = ExternalShape(node.as_external_ref_structured());
  if (!shape) {
    return Unsupported("external table reference has no PtgList form");
  }
  std::uint16_t flags = kNonresidentBit;
  if (shape->columns.size() == 2U) {
    flags |= kExternalRangeColumns;
  }
  flags |= static_cast<std::uint16_t>(shape->row_type << kRowTypeShift);
  flags |= static_cast<std::uint16_t>(ListType(cls) << kTypeShift);
  if (shape->row_type == kRowsCurrent) {
    flags |= kExternalThisRowBit;
  }
  emit_u8(out, kPtgList);
  emit_u8(out, kEptgList);
  emit_u16(out, ixti);
  emit_u16(out, flags);
  emit_u32(out, kExternalListIndex);
  emit_u16(out, 0U);
  emit_u16(out, 0U);
  emit_u8(extra, shape->columns.empty() ? 0U : 1U);
  emit_u16(extra, shape->row_type);
  RETURN_IF_ERROR(EmitExtraName(extra, node.as_external_ref_name()));
  if (!shape->columns.empty()) {
    emit_u16(extra, 0U);
    emit_u8(extra, static_cast<std::uint8_t>(shape->columns.size()));
    for (std::size_t i = 0; i < shape->columns.size(); ++i) {
      emit_u8(extra, i + 1U < shape->columns.size() ? 1U : 0U);
      emit_u16(extra, kExternalColumnKind);
      RETURN_IF_ERROR(EmitExtraName(extra, shape->columns[i]));
    }
  }
  return Expected<void, Error>::Ok();
}

std::uint32_t xlsb_table_id(const std::vector<TableMetadata>& tables, std::size_t index,
                            const std::unordered_set<std::uint32_t>& reserved) {
  const std::uint32_t own = tables[index].id;
  if (own != 0U && own != 0xFFFFFFFFU && reserved.count(own) == 0U &&
      std::none_of(tables.begin(), tables.begin() + static_cast<std::ptrdiff_t>(index),
                   [own](const TableMetadata& t) { return t.id == own; })) {
    return own;
  }
  std::unordered_set<std::uint32_t> taken;
  std::unordered_set<std::uint32_t> held = reserved;
  for (const TableMetadata& t : tables) {
    held.insert(t.id);
  }
  std::uint32_t next = 1;
  for (std::size_t i = 0; i <= index && i < tables.size(); ++i) {
    std::uint32_t id = tables[i].id;
    if (id == 0U || id == 0xFFFFFFFFU || reserved.count(id) != 0U || !taken.insert(id).second) {
      while (held.count(next) != 0U || taken.count(next) != 0U) {
        ++next;
      }
      id = next;
      taken.insert(id);
    }
    if (i == index) {
      return id;
    }
  }
  return 0U;
}

std::optional<std::int32_t> structured_ref_sheet(const parser::AstNode& node, const SheetRangeTable& ranges) {
  std::size_t index = 0;
  if (const TableMetadata* table = FindTable(ranges.tables, node.as_structured_ref_table(), &index)) {
    return static_cast<std::int32_t>(table->sheet_index);
  }
  if (const XlsbRetainedTable* retained = FindRetainedTable(ranges, node.as_structured_ref_table());
      retained != nullptr && retained->sheet_index) {
    return static_cast<std::int32_t>(*retained->sheet_index);
  }
  return std::nullopt;
}

Expected<void, Error> encode_ptg_list(std::vector<std::uint8_t>& out, const parser::AstNode& node, std::uint8_t cls,
                                      const SheetRangeTable& ranges) {
  std::size_t index = 0;
  const TableMetadata* table = FindTable(ranges.tables, node.as_structured_ref_table(), &index);
  // A table kept verbatim resolves through its retained identity and columns.
  TableMetadata retained_view;
  std::uint32_t table_id = 0;
  if (table != nullptr) {
    table_id = xlsb_table_id(*ranges.tables, index, ranges.reserved_table_ids);
  } else if (const XlsbRetainedTable* retained = FindRetainedTable(ranges, node.as_structured_ref_table());
             retained != nullptr && retained->sheet_index) {
    retained_view.sheet_index = *retained->sheet_index;
    for (const std::string& caption : retained->columns) {
      retained_view.columns.emplace_back();
      retained_view.columns.back().name = caption;
    }
    table = &retained_view;
    table_id = retained->id;
  }
  if (table == nullptr) {
    return Unsupported("structured reference names no table of this workbook");
  }
  std::optional<parser::StructuredRefPayload> parsed;
  if (node.as_structured_ref_modifier() == parser::StructuredRefModifier::None) {
    parsed = parser::parse_structured_ref_payload_text(node.as_structured_ref_column());
  }
  if (!parsed) {
    return Unsupported("structured reference payload has no PtgList form");
  }
  const parser::StructuredRefPayload& payload = *parsed;
  const std::optional<std::uint8_t> row_type = RowTypeFor(payload.specifiers);
  if (!row_type) {
    return Unsupported("structured reference selectors have no PtgRowType");
  }
  std::uint16_t col_first = 0;
  std::uint16_t col_last = 0;
  std::uint16_t columns = 0;
  if (!payload.columns.empty()) {
    const std::optional<std::uint16_t> first = ColumnIndex(*table, payload.columns.front());
    const std::optional<std::uint16_t> last = ColumnIndex(*table, payload.columns.back());
    if (!first || !last) {
      return Unsupported("structured reference names an unknown column");
    }
    col_first = std::min(*first, *last);
    col_last = std::max(*first, *last);
    columns = payload.columns.size() == 1U ? 1U : 2U;
  }
  const XtiEntry want{0U, static_cast<std::int32_t>(table->sheet_index), static_cast<std::int32_t>(table->sheet_index)};
  const auto xti = std::find(ranges.xti.begin(), ranges.xti.end(), want);
  if (xti == ranges.xti.end()) {
    return Unsupported("structured reference's table sheet has no ExternSheet entry");
  }
  if (xti - ranges.xti.begin() > 0xFFFF) {
    return Unsupported("structured reference's ExternSheet index exceeds 65535");
  }
  std::uint16_t flags = columns;
  flags |= static_cast<std::uint16_t>(*row_type << kRowTypeShift);
  flags |= static_cast<std::uint16_t>(ListType(cls) << kTypeShift);
  emit_u8(out, kPtgList);
  emit_u8(out, kEptgList);
  emit_u16(out, static_cast<std::uint16_t>(xti - ranges.xti.begin()));
  emit_u16(out, flags);
  emit_u32(out, table_id);
  emit_u16(out, col_first);
  emit_u16(out, col_last);
  return Expected<void, Error>::Ok();
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
