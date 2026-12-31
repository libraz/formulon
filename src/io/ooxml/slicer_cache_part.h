//
// The slicer cache parts of a workbook read against its pivot caches.
//
// Both stay raw passthrough XML: a pivot cache states the id slicers name it by in its definition's extension list, and
// a slicer cache part names that id in its `tabular` element.

#ifndef FORMULON_IO_OOXML_SLICER_CACHE_PART_H_
#define FORMULON_IO_OOXML_SLICER_CACHE_PART_H_

#include <cstdint>
#include <optional>
#include <string_view>

#include "pugixml.hpp"

namespace formulon {

class Workbook;

namespace pivot {
class PivotCache;
}  // namespace pivot

namespace io {
namespace ooxml {

inline constexpr std::string_view kSlicerCacheRelType =
    "http://schemas.microsoft.com/office/2007/relationships/slicerCache";

/// The id slicer caches name `cache` by; none when its definition states none.
std::optional<std::uint32_t> slicer_id_of(const pivot::PivotCache& cache);

/// True when the slicer cache `doc` is over the pivot cache slicers name by `id`.
bool is_over_pivot_cache(const pugi::xml_document& doc, std::uint32_t id);

/// True when a slicer cache of the workbook is over `cache`.
bool pivot_cache_has_slicers(const Workbook& wb, const pivot::PivotCache& cache);

}  // namespace ooxml
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_SLICER_CACHE_PART_H_
