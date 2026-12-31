// The records stream of the XLSB pivot cache bridge.

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "io/xlsb/pivot_cache_bridge_internal.h"
#include "pivot/record_access.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using namespace pivot_cache_bridge_detail;
using cache_records::CellKind;
using cache_records::RecordCell;

/// The indices of `cache`'s database fields, the ones a record holds a cell for.
std::vector<std::size_t> DatabaseFieldPositions(const pivot::PivotCache& cache) {
  std::vector<std::size_t> positions;
  for (std::size_t i = 0; i < cache.fields().size(); ++i) {
    if (cache.fields()[i].is_database_field) {
      positions.push_back(i);
    }
  }
  return positions;
}

bool WriteRecordCell(const pivot::PivotCache& cache, const pivot::PivotCacheRecord& record, std::size_t pos,
                     CellKind kind, bool as_date, bool date1904, RecordCell* out) {
  const Value& v = record.cells[pos];
  const pivot::PivotCacheField& field = cache.fields()[pos];
  const bool is_index = pivot::cell_is_shared_index(record, field, pos);
  const bool is_date = as_date || FlagAt(record.cell_is_date, pos);
  out->kind = kind;
  switch (kind) {
    case CellKind::kNumberOrBlank:
    case CellKind::kTextOrBlank:
    case CellKind::kDateOrBlank:
      if (!is_index && v.is_blank()) {
        out->kind = CellKind::kMissing;
        return true;
      }
      return WriteRecordCell(cache, record, pos,
                             kind == CellKind::kNumberOrBlank ? CellKind::kNumber
                             : kind == CellKind::kTextOrBlank ? CellKind::kText
                                                              : CellKind::kDate,
                             as_date, date1904, out);
    case CellKind::kNumberMixed:
    case CellKind::kNumberMixedBlank:
    case CellKind::kNumberMixedFraction:
    case CellKind::kNumberMixedFractionBlank:
      if (is_index || is_date) {
        return false;
      }
      if ((kind == CellKind::kNumberMixedBlank || kind == CellKind::kNumberMixedFractionBlank) && v.is_blank()) {
        out->kind = CellKind::kMissing;
        return true;
      }
      if (v.is_number()) {
        out->kind = CellKind::kNumber;
        out->number = v.as_number();
        return true;
      }
      if (v.is_text()) {
        out->kind = CellKind::kText;
        out->text = std::string(v.as_text());
        return true;
      }
      if (v.is_boolean()) {
        out->kind = CellKind::kBoolean;
        out->boolean = v.as_boolean();
        return true;
      }
      out->kind = CellKind::kError;
      return v.is_error() && CodeOfError(v.as_error(), &out->error);
    case CellKind::kTextMixed:
    case CellKind::kTextMixedBlank:
      if (is_index) {
        return false;
      }
      if (kind == CellKind::kTextMixedBlank && v.is_blank()) {
        out->kind = CellKind::kMissing;
        return true;
      }
      return WriteRecordCell(cache, record, pos,
                             is_date                                         ? CellKind::kDate
                             : kind == CellKind::kTextMixed && v.is_number() ? CellKind::kNumber
                                                                             : CellKind::kText,
                             as_date, date1904, out);
    case CellKind::kDateMixedBlank:
      if (!is_index && v.is_blank()) {
        out->kind = CellKind::kMissing;
        return true;
      }
      [[fallthrough]];
    case CellKind::kDateMixed:
      return WriteRecordCell(cache, record, pos, is_date ? CellKind::kDate : CellKind::kNumber, as_date, date1904, out);
    case CellKind::kBlankOnly:
      if (is_index || !v.is_blank()) {
        return false;
      }
      out->kind = CellKind::kMissing;
      return true;
    case CellKind::kMissing:
      return false;
    case CellKind::kSharedIndex: {
      if (!is_index || !v.is_number()) {
        return false;
      }
      const double index = v.as_number();
      if (!(index >= 0.0) || index != std::floor(index) || index > static_cast<double>(UINT32_MAX)) {
        return false;
      }
      out->index = static_cast<std::uint32_t>(index);
      return true;
    }
    case CellKind::kNumber:
      if (is_index || is_date || !v.is_number()) {
        return false;
      }
      out->number = v.as_number();
      return true;
    case CellKind::kError:
    case CellKind::kBoolean:
      return false;
    case CellKind::kText:
      if (is_index) {
        return false;
      }
      if (v.is_error()) {
        out->kind = CellKind::kError;
        return CodeOfError(v.as_error(), &out->error);
      }
      if (v.is_boolean()) {
        out->kind = CellKind::kBoolean;
        out->boolean = v.as_boolean();
        return true;
      }
      if (!v.is_text()) {
        return false;
      }
      out->text = std::string(v.as_text());
      return true;
    case CellKind::kDate: {
      if (is_index || !is_date || !v.is_number()) {
        return false;
      }
      auto date = record_date_from_serial(v.as_number(), date1904);
      if (!date) {
        return false;
      }
      out->date = date.value();
      return true;
    }
  }
  return false;
}

}  // namespace

namespace pivot_cache_bridge_detail {

Expected<void, Error> ReadRecords(const cache_records::PivotCacheRecordsDoc& doc, pivot::PivotCache& cache,
                                  bool date1904) {
  const std::size_t field_count = cache.fields().size();
  const std::vector<std::size_t> db_positions = DatabaseFieldPositions(cache);
  ResourceBudget slots(kMaxPivotCacheRecordCells, "pivot_cache_record_cells");
  std::vector<pivot::PivotCacheRecord>& records = cache.mutable_records();
  for (const std::vector<RecordCell>& row : doc.rows) {
    RETURN_IF_ERROR(slots.consume(1U + field_count));
    if (row.size() != db_positions.size()) {
      return Corrupt("record width does not match the database fields");
    }
    pivot::PivotCacheRecord record;
    record.cells.assign(field_count, Value::blank());
    record.cell_is_index.assign(field_count, false);
    for (std::size_t j = 0; j < row.size(); ++j) {
      const RecordCell& cell = row[j];
      const std::size_t pos = db_positions[j];
      switch (cell.kind) {
        case CellKind::kSharedIndex:
          // An index past the shared items is kept: Excel opens the book and refuses only a re-layout.
          record.cells[pos] = Value::number(static_cast<double>(cell.index));
          record.cell_is_index[pos] = true;
          break;
        case CellKind::kNumber:
          record.cells[pos] = Value::number(cell.number);
          break;
        case CellKind::kError: {
          ASSIGN_OR_RETURN(const ErrorCode code, ErrorOfCode(cell.error, "record error cell code"));
          record.cells[pos] = Value::error(code);
          break;
        }
        case CellKind::kBoolean:
          record.cells[pos] = Value::boolean(cell.boolean);
          break;
        case CellKind::kMissing:
          break;
        case CellKind::kNumberMixedFraction:
        case CellKind::kNumberMixedFractionBlank:
        case CellKind::kNumberOrBlank:
        case CellKind::kNumberMixed:
        case CellKind::kNumberMixedBlank:
        case CellKind::kTextOrBlank:
        case CellKind::kTextMixed:
        case CellKind::kTextMixedBlank:
        case CellKind::kDateOrBlank:
        case CellKind::kDateMixed:
        case CellKind::kDateMixedBlank:
        case CellKind::kBlankOnly:
          return Corrupt("record cell carries a field-only kind");
        case CellKind::kText:
          record.cells[pos] = Value::text(StoreText(cache, cell.text));
          break;
        case CellKind::kDate: {
          ASSIGN_OR_RETURN(const double serial, record_date_serial(cell.date, date1904));
          record.cells[pos] = Value::number(serial);
          record.cell_is_date.resize(field_count, false);
          record.cell_is_date[pos] = true;
          break;
        }
      }
    }
    records.push_back(std::move(record));
  }
  return Expected<void, Error>::Ok();
}

Expected<std::vector<std::uint8_t>, Error> WriteRecords(const pivot::PivotCache& cache, ByteSpan definition,
                                                        bool date1904, const PivotCacheWritePlan* plan) {
  auto kinds = cell_kinds_of_cache_definition(definition);
  if (!kinds) {
    return Unmeasured("record cells of a field without shared items holding blanks or more than one value type");
  }
  const std::vector<std::size_t> db_positions = DatabaseFieldPositions(cache);
  if (db_positions.size() != kinds.value().size()) {
    return NotWritable();
  }
  cache_records::PivotCacheRecordsDoc doc;
  doc.rows.reserve(cache.records().size());
  for (std::size_t r = 0; r < cache.records().size(); ++r) {
    const pivot::PivotCacheRecord& record = cache.records()[r];
    // Excel's save stops the stream at a record whose index does not read, keeping the whole count.
    if (pivot::record_has_unreadable_index(record)) {
      doc.stopped_count = static_cast<std::uint32_t>(cache.records().size());
      break;
    }
    // A calculated field added after the records leaves them without its trailing cell.
    if (record.cells.size() > cache.fields().size() ||
        (!db_positions.empty() && record.cells.size() <= db_positions.back())) {
      return NotWritable();
    }
    std::vector<RecordCell> row(db_positions.size());
    for (std::size_t j = 0; j < db_positions.size(); ++j) {
      const std::size_t pos = db_positions[j];
      const PivotCacheFieldWritePlan* field_plan = field_write_plan(plan, pos);
      // A derived field's cell indexes the shared item of its value.
      if (field_plan != nullptr && field_plan->derived) {
        if (kinds.value()[j] != CellKind::kSharedIndex || r >= field_plan->record_index.size()) {
          return NotWritable();
        }
        row[j].kind = CellKind::kSharedIndex;
        row[j].index = field_plan->record_index[r];
        continue;
      }
      const bool as_date = field_plan != nullptr && field_plan->dates;
      if (!WriteRecordCell(cache, record, pos, kinds.value()[j], as_date, date1904, &row[j])) {
        return NotWritable();
      }
    }
    // A group or calculated field's cell (the group number a load materialises) has no record cell.
    doc.rows.push_back(std::move(row));
  }
  auto bytes = encode_pivot_cache_records(doc, kinds.value());
  if (!bytes) {
    return NotWritable();
  }
  return std::move(bytes.value());
}

}  // namespace pivot_cache_bridge_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
