//
// A sheet's web-publish items as xlsb records: BrtBeginWebPubItems (u32 count), per item BrtBeginWebPubItem (u8 source
// type, u8 flags, three zero bytes, u32 id, RfX, u8 string flags, then the div id, the destination file and an optional
// title) and BrtEndWebPubItem, then BrtEndWebPubItems. The model keeps them as the retained `<webPublishItems>`
// worksheet child, so both formats read and write the one element.

#ifndef FORMULON_IO_XLSB_WEB_PUBLISH_RECORDS_H_
#define FORMULON_IO_XLSB_WEB_PUBLISH_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/xlsb/record.h"
#include "sheet_passthrough.h"

namespace formulon::io::xlsb {

/// The source-type byte of a BrtBeginWebPubItem that publishes a range.
inline constexpr std::uint8_t kWebPublishRange = 4U;

/// The `<webPublishItems>` element a web-publish block describes, from its records from BrtBeginWebPubItems up to but
/// not including BrtEndWebPubItems; nullopt when any record falls outside the layout above.
std::optional<std::string> decode_web_publish_items(const std::vector<XlsbRecord>& records);

/// Inserts the web-publish block for the retained `<webPublishItems>` child into the post-hyperlink tail, ahead of the
/// table parts; nothing when no item can be written or when the tail already holds a block kept as read. Chart and
/// PivotTable items, which Excel saves in neither format, are left out.
void splice_web_publish_items(std::vector<std::uint8_t>& after_hyperlinks, const WorksheetRawExtensions& children);

/// The items `splice_web_publish_items` leaves out because the records have no place for them, an unparsable
/// `<webPublishItems>` child counting as one.
std::size_t unwritten_web_publish_items(const WorksheetRawExtensions& children);

}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_WEB_PUBLISH_RECORDS_H_
