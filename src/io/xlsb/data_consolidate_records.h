//
// A sheet's data consolidation as xlsb records: BrtBeginDCon (u8 function, u8 flags), then, when it has references,
// BrtBeginDRefs (u32 count), one BrtDRef each (u16 kind, RfX, then the name, sheet and relationship-id strings) and
// BrtEndDRefs, then BrtEndDCon. The model keeps it as the retained `<dataConsolidate>` worksheet child, so both
// formats read and write the one element.

#ifndef FORMULON_IO_XLSB_DATA_CONSOLIDATE_RECORDS_H_
#define FORMULON_IO_XLSB_DATA_CONSOLIDATE_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/xlsb/record.h"
#include "sheet_passthrough.h"

namespace formulon::io::xlsb {

/// The `<dataConsolidate>` element a consolidation block describes, from its records from BrtBeginDCon up to but not
/// including BrtEndDCon; nullopt when any record falls outside the layout above.
std::optional<std::string> decode_data_consolidate(const std::vector<XlsbRecord>& records);

/// Inserts the consolidation block for the retained `<dataConsolidate>` child into the pre-merge tail, after the
/// protection, scenario, AutoFilter and sort-state records and ahead of the custom views; nothing when the sheet has
/// none, when the tail already holds a block kept as read, or when any part of the element falls outside the records.
void splice_data_consolidate(std::vector<std::uint8_t>& before_merges, const WorksheetRawExtensions& children);

/// The `<dataConsolidate>` children `splice_data_consolidate` leaves out.
std::size_t unwritten_data_consolidates(const WorksheetRawExtensions& children);

}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_DATA_CONSOLIDATE_RECORDS_H_
