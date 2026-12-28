//
// Workbook-level pivot anchor resolution. Given a sheet identity + a
// cell address, find the PivotTable (if any) whose layout bounds
// contain that cell. Pure structural lookup -- no evaluation, no I/O.
//
// Used primarily by GETPIVOTDATA to identify which pivot table the
// caller's anchor argument addresses.
//
// Performance: linear scan over `Workbook::sheets()` and each sheet's
// `pivot_tables()`. Workbooks typically have fewer than 10 pivots; if
// hot, lift to a per-sheet R-tree later.

#ifndef FORMULON_PIVOT_PIVOT_INDEX_H_
#define FORMULON_PIVOT_PIVOT_INDEX_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>

namespace formulon {
class Workbook;
class Sheet;
class Value;
namespace pivot {

class PivotTable;
class PivotCache;
struct PivotCacheRecord;
struct PivotItem;
struct ItemIdentity;

/// Returns the pivot table whose layout bounds contain `(row, col)` on
/// the sheet identified by `sheet_name`. Sheet name comparison uses
/// locale-independent Unicode simple case folding (matching
/// `EvalContext::resolve_ref`; this is not full Excel-equivalence).
/// Returns `nullptr` when no pivot covers that cell, the sheet is
/// unknown, or `wb` has no sheets.
const PivotTable* find_pivot_at_anchor(const Workbook& wb, std::string_view sheet_name, std::uint32_t row,
                                       std::uint32_t col) noexcept;

/// Whether writing `name` collides (`sheet_names::write_collides`) with a pivot
/// table on `sheet` other than the one at position `self`; pass `sheet.pivot_tables().size()`
/// as `self` for a name no pivot holds yet.
bool pivot_name_taken(const Sheet& sheet, std::string_view name, std::size_t self) noexcept;

/// Resolves the cache value item `item` of field `field_index` binds to:
/// `shared_items[item.cache_index]` of the positionally-matching cache
/// field, or `group_items[item.cache_index]` of a grouped field. Returns
/// `nullptr` when the cache does not cover the field or the index falls
/// outside those items: such an item has no trustworthy binding.
const Value* pivot_item_cache_value(const PivotCache& cache, std::size_t field_index, const PivotItem& item);

/// The record value item `item` of field `field_index` stands for, which an
/// axis node carries as its identity: the shared item it binds to, or a grouped
/// field's group-item number. Empty for an item without a resolvable binding.
std::optional<Value> pivot_item_record_value(const PivotCache& cache, std::size_t field_index, const PivotItem& item);

/// The identity of the node item `item` of field `field_index` binds to: `pivot_item_record_value`, marked as a date
/// when the shared item it binds to is one. Empty for an item without a resolvable binding.
std::optional<ItemIdentity> pivot_item_identity(const PivotCache& cache, std::size_t field_index,
                                                const PivotItem& item);

/// The identity of shared item `k` of field `field_index`: the item, marked as a date when the cache holds it as one.
/// `k` must index the field's shared items.
ItemIdentity shared_item_identity(const PivotCache& cache, std::size_t field_index, std::size_t k);

/// The identity of the node `record` lands on in field `field_index`: `axis_cell_value`, marked as a date when the
/// record holds a date there and the field is not grouped. `date1904` is the workbook epoch.
ItemIdentity axis_cell_identity(const PivotCache& cache, const PivotCacheRecord& record, std::size_t field_index,
                                bool date1904);

/// The label item `item` of field `field_index` is drawn and matched with:
/// its own `name` when set, else the display string of the cache value it
/// binds to, else empty. An item built by cache index carries no name
/// until a load resolves it, so evaluation reads labels through this
/// instead of `PivotItem::name`.
std::string pivot_item_label(const PivotCache& cache, std::size_t field_index, const PivotItem& item);

/// Fills in the names a pivot-table definition could not resolve at
/// read time because the bound cache had not been loaded yet.
///
/// The OOXML pivot-table part identifies its source columns positionally
/// (a `<pivotField>` matches the cache field at the same index) and its
/// items by a cache index (`<item x="N">`), never by name. This helper,
/// run once both the table and its `PivotCache` are in memory, fills:
///   * each `PivotField::source_name` that is still empty, from the
///     positionally-matching cache field's name; and
///   * each `PivotItem::name` that is still empty, from
///     `pivot_item_label`; and
///   * each decoded `PivotFilter::field_name` that is still empty, from
///     the source name of the field its `PivotFilterSource` points at.
///
/// Names already set (e.g. through the C API, or a `<pivotField name=...>`
/// captured as `custom_name`) are left untouched. Fields the cache does
/// not cover (index out of range) are skipped. Without this, GETPIVOTDATA
/// on a loaded workbook cannot match a field by its source-column name.
void resolve_pivot_names(PivotTable& table, const PivotCache& cache);

/// Materialises every cache's group fields (`materialize_group_fields`)
/// under the workbook's date epoch, then runs `resolve_pivot_names` for
/// every pivot table in the workbook, binding each to its cache via
/// `Workbook::find_pivot_cache`. Intended to be called once by the OOXML
/// reader after both the pivot tables and their caches are in memory,
/// keeping the reader-side hook to a single line. Tables whose cache id is
/// unknown are left unresolved (no crash), matching the reader's tolerant
/// contract.
void resolve_all_pivot_names(Workbook& wb);

}  // namespace pivot
}  // namespace formulon

#endif  // FORMULON_PIVOT_PIVOT_INDEX_H_
