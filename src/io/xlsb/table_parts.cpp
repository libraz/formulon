// Table parts at the package level: reading a sheet's table parts, loading
// them into the model, carrying unreadable ones through, and allocating the
// paths and relationship ids the writer encodes them under.

#include <algorithm>
#include <optional>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell_style_save_plan.h"
#include "io/ooxml/emission_plan.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml_defs.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/table_records.h"
#include "io/xlsb/table_records_internal.h"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/strings.h"
#include "utils/structured_log.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using detail::ClearColumnHeaders;
using detail::FindListParts;
using detail::ListPartsBlock;
using detail::ReadRetainedIdentity;
using detail::ReleaseSheetTables;
using detail::TableFormulaCells;

/// The sheet of `wb` holding the cells `operand` names in a table of sheet `own`, or nullopt when they are another
/// workbook's, a removed sheet's or on several sheets.
std::optional<std::size_t> OperandSheet(const Workbook& wb, std::size_t own,
                                        const TableFormulaCells::Operand& operand) {
  if (!operand.ixti) {
    return own;
  }
  const std::vector<XlsbExternSheetEntry>& sheets = wb.sheet(own).xlsb_tail().extern_sheets;
  if (*operand.ixti >= sheets.size()) {
    return std::nullopt;
  }
  const XlsbExternSheetEntry& entry = sheets[*operand.ixti];
  if (entry.unresolved || entry.external_book != 0U || entry.first.empty() || entry.first != entry.last) {
    return std::nullopt;
  }
  const std::size_t index = wb.sheet_index_by_name(entry.first);
  return index < wb.sheet_count() ? std::optional<std::size_t>(index) : std::nullopt;
}

}  // namespace

void read_xlsb_table_parts(const ZipReader& zip, std::size_t sheet_index, const std::vector<UnknownRelationship>& rels,
                           XlsbTableParts& out) {
  for (const UnknownRelationship& rel : rels) {
    if (rel.type != kRelTable || rel.target_external || !zip.has_entry(rel.target)) {
      continue;
    }
    auto bytes = zip.read_entry(rel.target);
    if (!bytes) {
      continue;
    }
    XlsbTableParts::Part part;
    ReadDiagnostics read;
    auto table =
        read_table_bin(ByteSpan{bytes.value().data(), bytes.value().size()}, sheet_index, &part.formulas, &read);
    if (!table) {
      StructuredLog("xlsb.table.retained_raw")
          .field("part", rel.target)
          .field("reason", table.error().message())
          .warn();
      XlsbTableParts::Unreadable unreadable;
      unreadable.sheet_index = sheet_index;
      unreadable.rel_id = rel.id;
      unreadable.path = rel.target;
      unreadable.cleared_bytes = ClearColumnHeaders(bytes.value(), &unreadable.header_drops);
      const bool kept = unreadable.cleared_bytes.has_value();
      out.unreadable.push_back(std::move(unreadable));
      // Structured references into a kept part still resolve by identity and captions; an empty rel_id keeps the
      // entry out of every sheet's LISTPARTS match. A part the load drops is left out, so a reference into it does
      // not decode.
      if (auto head = kept ? ReadRetainedIdentity(bytes.value()) : std::nullopt) {
        part.sheet_index = sheet_index;
        part.table = std::move(*head);
        part.table.sheet_index = sheet_index;
        out.parts.push_back(std::move(part));
      }
      continue;
    }
    part.sheet_index = sheet_index;
    part.rel_id = rel.id;
    part.path = rel.target;
    part.table = std::move(table.value());
    // The read framed every record, so the slots it dropped are locatable.
    std::uint32_t cleared = 0;
    if (read.skipped_feature_count != 0U) {
      if (auto cleared_bytes = ClearColumnHeaders(bytes.value(), &cleared)) {
        part.cleared_bytes = std::move(*cleared_bytes);
        part.header_drops = cleared;
      }
    }
    out.parts.push_back(std::move(part));
  }
}

std::vector<TableMetadata> xlsb_table_directory(const XlsbTableParts& parts) {
  std::vector<TableMetadata> out;
  out.reserve(parts.parts.size());
  for (const XlsbTableParts::Part& part : parts.parts) {
    out.push_back(part.table);
  }
  return out;
}

std::vector<std::string> load_xlsb_tables(
    Workbook& wb, XlsbTableParts parts, const std::vector<std::string>& sheet_names,
    const std::vector<XlsbName>& name_table, const std::vector<XlsbSheetRange>& sheet_ranges,
    const XlsbExternalBooks& external_books, std::unordered_set<std::string>& consumed_parts,
    std::unordered_map<std::string, std::vector<std::uint8_t>>& retained_bytes, ReadDiagnostics& diagnostics) {
  // Formulas decode against every readable table, as the cells did.
  const std::vector<TableMetadata> directory = xlsb_table_directory(parts);
  std::vector<TableMetadata> tables;
  std::vector<std::string> dropped;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    std::vector<std::string> released;
    const std::optional<ListPartsBlock> block = FindListParts(split_records(wb.sheet(i).xlsb_tail().after_hyperlinks));
    const FeatureFormulaReadContext ctx{sheet_names, name_table, sheet_ranges, external_books, i};
    for (const std::string& rel_id : block ? block->rel_ids : std::vector<std::string>{}) {
      auto it = std::find_if(parts.parts.begin(), parts.parts.end(), [&](const XlsbTableParts::Part& part) {
        return part.sheet_index == i && part.rel_id == rel_id;
      });
      if (it == parts.parts.end()) {
        continue;
      }
      if (auto status = decode_table_formulas(it->table, it->formulas, ctx, &directory); !status) {
        StructuredLog("xlsb.table.retained_raw")
            .field("part", it->path)
            .field("reason", status.error().message())
            .warn();
        continue;
      }
      tables.push_back(std::move(it->table));
      consumed_parts.insert(it->path);
      released.push_back(rel_id);
    }
    for (const XlsbTableParts::Unreadable& part : parts.unreadable) {
      if (part.sheet_index == i && !part.cleared_bytes) {
        StructuredLog("xlsb.table.unreadable_dropped").field("part", part.path).warn();
        ++diagnostics.skipped_feature_count;
        consumed_parts.insert(part.path);
        consumed_parts.insert(ooxml::rels_path_for_part(part.path));
        released.push_back(part.rel_id);
        dropped.push_back(part.path);
      }
    }
    if (!released.empty()) {
      ReleaseSheetTables(wb.sheet(i), released);
    }
  }
  // A part that stays passthrough is written back with its column header slots cleared. A part related from two
  // sheets is still one part, counted once.
  std::unordered_set<std::string> counted;
  for (XlsbTableParts::Part& part : parts.parts) {
    if (part.header_drops == 0U || !counted.insert(part.path).second) {
      continue;
    }
    diagnostics.skipped_feature_count += part.header_drops;
    if (consumed_parts.count(part.path) == 0U) {
      retained_bytes[part.path] = std::move(part.cleared_bytes);
    }
  }
  for (XlsbTableParts::Unreadable& part : parts.unreadable) {
    if (part.cleared_bytes && part.header_drops != 0U && counted.insert(part.path).second) {
      diagnostics.skipped_feature_count += part.header_drops;
      retained_bytes[part.path] = std::move(*part.cleared_bytes);
    }
  }
  for (TableMetadata& table : tables) {
    for (TableColumn& column : table.columns) {
      for (std::string* text : {&column.calculated_column_formula, &column.totals_row_formula}) {
        if (!text->empty()) {
          *text = wb.ingest_stored_table_formula(*text, Workbook::FormulaSource::kRendered);
        }
      }
    }
  }
  wb.set_tables(std::move(tables));
  return dropped;
}

std::vector<XlsbRetainedTable> xlsb_retained_tables(const Workbook& wb) {
  std::vector<XlsbRetainedTable> out;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (!strings::starts_with(part.path, "xl/tables/") || !strings::ends_with(part.path, ".bin")) {
      continue;
    }
    TableFormulaCells cells;
    std::optional<TableMetadata> head = ReadRetainedIdentity(part.bytes, &cells);
    if (!head) {
      continue;
    }
    XlsbRetainedTable table;
    table.id = head->id;
    table.name = std::move(head->name);
    table.display_name = std::move(head->display_name);
    table.ref = std::move(head->ref);
    for (TableColumn& column : head->columns) {
      table.columns.push_back(std::move(column.name));
    }
    for (std::size_t i = 0; i < wb.sheet_count() && !table.sheet_index; ++i) {
      for (const UnknownRelationship& rel : wb.sheet(i).unknown_relationships()) {
        if (rel.target == part.path) {
          table.sheet_index = i;
          break;
        }
      }
    }
    if (table.sheet_index) {
      for (const TableFormulaCells::Operand& operand : cells.operands) {
        if (const std::optional<std::size_t> sheet = OperandSheet(wb, *table.sheet_index, operand)) {
          table.formula_cells.emplace_back(*sheet, operand.rect);
        }
      }
      table.formula_cells_unknown = cells.unknown;
    }
    out.push_back(std::move(table));
  }
  return out;
}

std::optional<std::vector<std::uint8_t>> drop_unsaved_table_cell_styles(const std::vector<std::uint8_t>& bytes,
                                                                        const CellStyleSavePlan& style_plan) {
  // Both records hold three names, then the three cell-style names, after a fixed prefix.
  constexpr std::size_t kListNamesOffset = 64;
  constexpr std::size_t kColumnNamesOffset = 24;
  constexpr int kNameCount = 3;
  const std::vector<FramedRecord> recs = split_records(bytes);
  std::vector<std::uint8_t> out;
  out.reserve(bytes.size());
  bool changed = false;
  for (const FramedRecord& rec : recs) {
    const std::size_t names_offset = rec.type == kBrtBeginList      ? kListNamesOffset
                                     : rec.type == kBrtBeginListCol ? kColumnNamesOffset
                                                                    : 0U;
    if (names_offset == 0U) {
      append_record(out, bytes, rec);
      continue;
    }
    if (rec.payload.size < names_offset) {
      return std::nullopt;
    }
    const std::uint8_t* data = rec.payload.data;
    ByteSpan cursor{data + names_offset, rec.payload.size - names_offset};
    for (int i = 0; i < kNameCount; ++i) {
      if (!read_xlnullablewidestring(cursor)) {
        return std::nullopt;
      }
    }
    std::vector<std::uint8_t> payload(data, data + (rec.payload.size - cursor.size));
    bool dropped = false;
    for (int i = 0; i < kNameCount; ++i) {
      const std::size_t begin = rec.payload.size - cursor.size;
      const auto style = read_xlnullablewidestring(cursor);
      if (!style) {
        return std::nullopt;
      }
      if (!style.value().empty() && !saved_file_names_cell_style(style_plan, style.value())) {
        emit_xlnullablewidestring(payload, std::nullopt);
        dropped = true;
      } else {
        payload.insert(payload.end(), data + begin, data + (rec.payload.size - cursor.size));
      }
    }
    if (!dropped) {
      append_record(out, bytes, rec);
      continue;
    }
    payload.insert(payload.end(), data + (rec.payload.size - cursor.size), data + rec.payload.size);
    emit_record(out, rec.type, payload);
    changed = true;
  }
  if (!changed) {
    return std::nullopt;
  }
  return out;
}

std::vector<XlsbTablePart> encode_sheet_tables(const Workbook& wb, std::size_t sheet_index,
                                               const FeatureFormulaWriteContext& ctx,
                                               const CellStyleSavePlan& style_plan,
                                               const std::unordered_set<std::string>& taken_rel_ids,
                                               PartNumberAllocator& numbers, std::uint32_t* lost) {
  std::vector<XlsbTablePart> parts;
  std::size_t next_rel = 1;
  for (std::size_t index = 0; index < wb.tables().size(); ++index) {
    const TableMetadata& table = wb.tables()[index];
    if (table.sheet_index != sheet_index) {
      continue;
    }
    const std::uint32_t id = xlsb_table_id(wb.tables(), index, ctx.sheet_ranges.reserved_table_ids);
    std::vector<std::uint8_t> bytes = write_table_bin(table, id, ctx, style_plan, lost);
    if (bytes.empty()) {
      continue;
    }
    XlsbTablePart part;
    part.path = ClaimPartPath(numbers, "xl/tables/table" + std::to_string(id) + ".bin", /*with_rels=*/false);
    do {
      part.rel_id = rel_id_text(next_rel++);
    } while (taken_rel_ids.count(part.rel_id) != 0U);
    part.bytes = std::move(bytes);
    parts.push_back(std::move(part));
  }
  return parts;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
