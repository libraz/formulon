//
// Implementation of the XLSB external-link part writer. See
// `io/xlsb/external_link_writer.h`.

#include "io/xlsb/external_link_writer.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "external_book.h"
#include "io/external_link_use.h"
#include "io/ooxml/relationship_writer.h"
#include "io/ooxml_defs.h"
#include "io/stored_cell_error.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "parser/external_book_spelling.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// Records of the part `XlsbRecordType` does not list, because the reader
// skips them. Payloads below are the ones Excel 365 writes.
constexpr std::uint16_t kBrtExternNameBits = 586;

constexpr std::uint8_t kAcVersionPayload[] = {0x01, 0x00, 0x06, 0x11, 0x00, 0x80};
constexpr std::uint8_t kNameBitsPayload[] = {0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00};

struct LinkRelIds {
  std::string target;
  std::string absolute;  // Empty without an absolute URL.
  std::string relative;  // Empty without a relative URL.
};

/// The rel ids the part names its target and alternate URLs by: the spelled
/// ones, else `rId1` / `rId2` as Excel numbers them.
LinkRelIds RelIdsOf(const ExternalLinkRecord& link, const ExternalLinkSpelling& spelling) {
  LinkRelIds ids;
  ids.target = link.body_rel_id.empty() ? std::string("rId1") : link.body_rel_id;
  if (!spelling.absolute_target.empty()) {
    ids.absolute = spelling.absolute_rel_id;
    if (ids.absolute.empty() || ids.absolute == ids.target) {
      ids.absolute = ids.target == "rId2" ? "rId1" : "rId2";
    }
  }
  if (!spelling.relative_target.empty()) {
    ids.relative = spelling.relative_rel_id;
    if (ids.relative.empty() || ids.relative == ids.target || ids.relative == ids.absolute) {
      for (const char* candidate : {"rId3", "rId2", "rId1"}) {
        if (ids.target != candidate && ids.absolute != candidate) {
          ids.relative = candidate;
          break;
        }
      }
    }
  }
  return ids;
}

/// A name's stored target: an absolute cell or rectangle on one sheet of the
/// supporting workbook, in the part's 16-bit-row layout, `#REF!` when the
/// cache cannot resolve it, and no body (cce 0) for a name the book does not
/// declare.
void EmitNameFormula(std::vector<std::uint8_t>& p, const ExternalBookName* name) {
  constexpr std::uint32_t kMaxField = 0xFFFFU;
  if (name == nullptr || !name->exists) {
    emit_u32(p, 0U);  // cce
    return;
  }
  const bool encodable = name->resolvable && name->sheet <= kMaxField && name->row <= kMaxField &&
                         name->col <= kMaxField && name->row_end <= kMaxField && name->col_end <= kMaxField;
  if (!encodable) {
    emit_u32(p, 2U);  // cce
    emit_u8(p, kPtgErr);
    emit_u8(p, static_cast<std::uint8_t>(ooxml_code(ErrorCode::Ref)));
    return;
  }
  const auto field = [&p](std::uint32_t v) { emit_u16(p, static_cast<std::uint16_t>(v)); };
  if (!name->is_range) {
    emit_u32(p, 9U);  // cce
    emit_u8(p, kPtgRef3d);
    field(name->sheet);
    field(name->sheet);
    field(name->row);
    field(name->col);
    return;
  }
  emit_u32(p, 13U);  // cce
  emit_u8(p, kPtgArea3d);
  field(name->sheet);
  field(name->sheet);
  field(name->row);
  field(name->row_end);
  field(name->col);
  field(name->col_end);
}

/// The cached name `tables.names[i]` stands for: the `i`-th cache entry, or
/// none for a name appended because a formula names it (the book declares
/// no such name).
const ExternalBookName* CachedName(const ExternalBook& book, std::size_t i) {
  return i < book.names.size() ? &book.names[i] : nullptr;
}

/// One cached sheet: its table, then a row header before each run of cells
/// sharing a row. `[first, last)` are the sheet's cache keys in ascending order.
void EmitSheetTable(std::vector<std::uint8_t>& out, const ExternalBook& book, std::uint32_t sheet,
                    const std::uint64_t* first, const std::uint64_t* last) {
  std::vector<std::uint8_t> p;
  emit_u32(p, sheet);
  emit_u8(p, book.sheet_saves_refresh_error(sheet) ? kExternTableRefreshError : std::uint8_t{0});
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginExternTable), p);
  const std::uint64_t base = ExternalBook::cell_key(sheet, 0, 0);
  const std::uint64_t row_unit = ExternalBook::cell_key(0, 1, 0);
  bool row_open = false;
  std::uint32_t current_row = 0;
  for (const std::uint64_t* it = first; it != last; ++it) {
    const std::uint64_t key = *it;
    const ExternalCell& cell = book.cells.at(key);
    const Value value = cell.resolved();
    if (value.is_blank()) {
      continue;
    }
    const auto row = static_cast<std::uint32_t>((key - base) / row_unit);
    const auto col = static_cast<std::uint32_t>((key - base) % row_unit);
    if (!row_open || row != current_row) {
      p.clear();
      emit_u32(p, row);
      emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtExternRowHdr), p);
      row_open = true;
      current_row = row;
    }
    p.clear();
    emit_u32(p, col);
    XlsbRecordType type = XlsbRecordType::BrtExternCellReal;
    if (value.is_number() && std::isfinite(value.as_number())) {
      emit_double(p, value.as_number());
    } else if (value.is_boolean()) {
      type = XlsbRecordType::BrtExternCellBool;
      emit_u8(p, value.as_boolean() ? 1U : 0U);
    } else if (value.is_error() || value.is_number()) {
      type = XlsbRecordType::BrtExternCellError;
      const ErrorCode error = value.is_error() ? stored_cell_error(value.as_error()) : ErrorCode::Num;
      emit_u8(p, static_cast<std::uint8_t>(ooxml_code(error)));
    } else if (value.is_text()) {
      type = XlsbRecordType::BrtExternCellString;
      emit_xlwidestring(p, cell.text);
    } else {
      continue;  // No other kind is cached.
    }
    emit_record(out, static_cast<std::uint16_t>(type), p);
  }
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternTable), ByteSpan{});
}

}  // namespace

std::vector<const ExternalLinkRecord*> written_external_links(const Workbook& wb) {
  // An OLE or DDE link is no supporting workbook; a formula naming one
  // keeps its cached value.
  std::vector<const ExternalLinkRecord*> links = wb.external_links_by_index(/*skip_ole_dde=*/true);
  const std::vector<std::uint32_t> kept = written_external_link_indices(wb, SavedPackage::kXlsb);
  links.erase(std::remove_if(links.begin(), links.end(),
                             [&kept](const ExternalLinkRecord* r) {
                               return !std::binary_search(kept.begin(), kept.end(), r->index);
                             }),
              links.end());
  return links;
}

std::string external_link_part_path(std::size_t position) {
  return "xl/externalLinks/externalLink" + std::to_string(position) + ".bin";
}

std::vector<std::uint8_t> build_external_link_bin(const Workbook& wb, const ExternalLinkRecord& link,
                                                  const XlsbLinkTables& tables) {
  const LinkRelIds ids = RelIdsOf(link, spell_link(wb, link));
  const ExternalBook& book = link.book;
  std::vector<std::uint8_t> out;
  std::vector<std::uint8_t> p;

  emit_u16(p, 0);  // sbt: a workbook
  emit_xlnullablewidestring(p, std::string_view(ids.target));
  emit_xlnullablewidestring(p, std::nullopt);
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginExternalBook), p);

  if (!ids.absolute.empty() || !ids.relative.empty()) {
    emit_record(out, kAcBegin, ByteSpan{kAcVersionPayload, sizeof(kAcVersionPayload)});
    p.clear();
    emit_u32(p, 0);
    emit_u32(p, 0);
    emit_xlwidestring(p, ids.absolute);
    emit_xlwidestring(p, ids.relative);
    emit_record(out, kBrtAlternateUrls, p);
    emit_record(out, kAcEnd, ByteSpan{});
  }

  p.clear();
  emit_u32(p, static_cast<std::uint32_t>(tables.sheet_names.size()));
  for (const std::string& sheet : tables.sheet_names) {
    emit_xlwidestring(p, sheet);
  }
  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtSupTabs), p);

  for (std::size_t i = 0; i < tables.names.size(); ++i) {
    p.clear();
    emit_xlwidestring(p, tables.names[i]);
    emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtExternNameStart), p);
    p.clear();
    EmitNameFormula(p, CachedName(book, i));
    emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtExternNameFmla), p);
    emit_record(out, kBrtExternNameBits, ByteSpan{kNameBitsPayload, sizeof(kNameBitsPayload)});
    emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtExternNameEnd), ByteSpan{});
  }

  const std::vector<std::uint64_t> keys = book.sorted_cell_keys();
  for (std::uint32_t sheet = 0; sheet < tables.sheet_names.size(); ++sheet) {
    const auto lo = std::lower_bound(keys.begin(), keys.end(), ExternalBook::cell_key(sheet, 0, 0));
    // A sheet without cached data writes none of the cells its cache may still hold.
    const auto hi =
        book.sheet_has_data(sheet) ? std::lower_bound(lo, keys.end(), ExternalBook::cell_key(sheet + 1U, 0, 0)) : lo;
    EmitSheetTable(out, book, sheet, keys.data() + (lo - keys.begin()), keys.data() + (hi - keys.begin()));
  }

  emit_record(out, static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternalBook), ByteSpan{});
  return out;
}

std::string build_external_link_rels(const Workbook& wb, const ExternalLinkRecord& link) {
  const ExternalLinkSpelling spelling = spell_link(wb, link);
  const LinkRelIds ids = RelIdsOf(link, spelling);
  std::string out;
  out.append(kXmlDecl);
  BeginRelationships(out);
  // Excel lists the relative URL, then the absolute one, then the target.
  if (!ids.relative.empty()) {
    AppendRelationship(out, ids.relative, kRelExternalLinkPath, spelling.relative_target, /*target_external=*/true,
                       /*escape_target=*/true);
  }
  if (!ids.absolute.empty()) {
    AppendRelationship(out, ids.absolute, kRelExternalLinkPath, spelling.absolute_target, /*target_external=*/true,
                       /*escape_target=*/true);
  }
  // A missing-path target is stored decoded and re-encoded with only a space and `%` escaped, as Excel does.
  const std::string target = link.target_path_missing
                                 ? parser::percent_encode_target(parser::percent_decode(spelling.target))
                                 : spelling.target;
  AppendRelationship(out, ids.target, link.target_path_missing ? kRelExternalLinkPathMissing : kRelExternalLinkPath,
                     target, link.target_external, /*escape_target=*/true);
  EndRelationships(out);
  return out;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
