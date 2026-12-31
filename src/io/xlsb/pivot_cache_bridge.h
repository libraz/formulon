//
// Bridge between the XLSB pivot cache parts (definition + records) and the
// in-memory `pivot::PivotCache`. Reading fills the members the xlsx cache
// reader fills for the same cache, spelled the way that reader stores them
// (root attributes as text, `<sharedItems>` hints, `<fieldGroup>`, the
// `<calculatedItem>` formula text, the cache `extLst` as raw XML), so a cache
// read from an .xlsb and from its .xlsx twin compare equal. Writing encodes
// from the model alone.
//
// Members only the xlsx route carries, refused on write when they hold data:
// `cache_source_children_xml`, `trailing_children_xml`, any extLst other than
// the x14 cache definition and dataSourceClean, `PivotCacheField::formula`,
// `extra_attrs`, `trailing_children_xml`, `SharedItemsHints::extra_attrs`,
// a calculated item's `extra_children_xml` and `@field`. A discrete group is
// written only as measured (directly over an ungrouped database field of
// fewer than four items); a refused group names its shape in the error.
// An explicit `refreshOnLoad="0"` is written as the clear flag (the record
// has no presence bit). `cache_id` lives in the workbook part.

#ifndef FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_H_
#define FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "excel_profile.h"
#include "io/pivot_cache_writer.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "io/zip_reader.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_formula_host.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {

/// The two parts of one pivot cache.
struct XlsbPivotCacheParts {
  std::vector<std::uint8_t> definition;  ///< `xl/pivotCache/pivotCacheDefinitionN.bin`.
  std::vector<std::uint8_t> records;     ///< `xl/pivotCache/pivotCacheRecordsN.bin`; empty with `saveData` off.
};

/// Decodes a cache from its definition and records parts; a cache saved
/// without its data (`saveData` off) has no records part and ignores
/// `records_part`. `date1904` is the workbook's date system. Errors are the codecs' (kIoXlsbRecordCorrupt,
/// kIoXlsbRecordTruncated, kIoXlsbUnknownRecord, kIoXlsbUnsupportedPtg),
/// kIoXlsbUnknownRecord with an "unmeasured" message for a record state with
/// no Excel-saved sample, and kSecurityResourceLimit past
/// `kMaxPivotCacheRecordCells`. `names` is the workbook's name table as `later_function_names` filters it, by which a
/// calculated formula names a function without an id.
Expected<pivot::PivotCache, Error> pivot_cache_from_xlsb(ByteSpan definition_part, ByteSpan records_part, bool date1904,
                                                         const std::vector<XlsbName>& names = {});

/// Decodes a cache from its definition part alone, keeping `records_part`, a records stream
/// `pivot_cache_from_xlsb` refused, as read: the cache holds no records (`records_invalid`), saves the definition's
/// record count, and an `.xlsb` save writes the stream back unchanged. Errors are the definition codec's.
Expected<pivot::PivotCache, Error> pivot_cache_keeping_unread_records(ByteSpan definition_part, ByteSpan records_part,
                                                                      bool date1904,
                                                                      const std::vector<XlsbName>& names = {});

/// `names` with the text of every record but the `_xlfn.` ones cleared: a calculated formula names functions alone, so
/// one whose token reaches any other record does not read.
std::vector<XlsbName> later_function_names(std::vector<XlsbName> names);

/// True when a calculated formula of the cache definition part `definition` names a record of its workbook, whose
/// number another save may give to another name: one that does not decode without the workbook's tables.
bool names_workbook_records(const std::vector<std::uint8_t>& definition);

/// Appends to `names` the `_xlfn.` records the tokens of `cache`'s calculated formulas name, each not yet in `seen`,
/// with their marks. Runs under the workbook's `eval::ScopedEvalProfile`.
void collect_calculated_formula_names(const pivot::PivotCache& cache, std::vector<std::string>& names, NameSet& seen,
                                      PlaceholderMarks& marks);

/// Encodes `cache` as its two parts; the definition names its records part
/// by `records_rel_id`. With `saveData` off there is no records part. `formulas` holds the cache's calculated
/// formulas as `Workbook::parse_pivot_cache_formulas` parses them. `plan`, built for `date1904`, is the cache's write
/// plan as the `.xlsx` writer takes it: a derived field is written with its shared items and its records index them.
/// A field without a number format is written with format 0. A model state the records cannot hold, or one with no
/// Excel-saved sample, is kIoFeatureNotWritable (`kind=pivot_cache`). `names` maps the `_xlfn.` records the save
/// declares (`BuildLaterFunctionTable`); a formula calling a later function outside it is not writable.
Expected<XlsbPivotCacheParts, Error> pivot_cache_to_xlsb(const pivot::PivotCache& cache,
                                                         pivot::ParsedCacheFormulas formulas, bool date1904,
                                                         ExcelHost host, std::string_view records_rel_id,
                                                         const PivotCacheWritePlan* plan = nullptr,
                                                         const NameTable& names = {});

/// A cache definition part kept from load, as Excel 16.118 saves it: Autorefresh listed last in its version info,
/// the block added after the x14 one when absent. A part with no x14 block, or one that does not frame, is unchanged.
std::vector<std::uint8_t> with_saved_version_info(const std::vector<std::uint8_t>& definition);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_PIVOT_CACHE_BRIDGE_H_
