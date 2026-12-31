//
// A sheet's custom properties as xlsb records: one BrtBigName per property (the name, then the relationship id of the
// part holding the value, both wide strings), with no record around them. The model keeps them as the retained
// `<customProperties>` worksheet child, so both formats read and write the one element.

#ifndef FORMULON_IO_XLSB_CUSTOM_PROPERTY_RECORDS_H_
#define FORMULON_IO_XLSB_CUSTOM_PROPERTY_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "io/zip_reader.h"
#include "sheet_passthrough.h"

namespace formulon::io::xlsb {

/// The `<customPr>` element a BrtBigName payload describes; nullopt when it is not two strings and nothing else.
std::optional<std::string> decode_custom_property(ByteSpan payload);

/// Replaces the retained `<customProperties>` child with one holding `properties`, in order.
void write_custom_properties(WorksheetRawExtensions& children, const std::vector<std::string>& properties);

/// Inserts a BrtBigName per property of the retained `<customProperties>` child into the post-hyperlink tail, after
/// the print records.
void splice_custom_properties(std::vector<std::uint8_t>& after_hyperlinks, const WorksheetRawExtensions& children);

/// The properties `splice_custom_properties` leaves out because the record has no place for them, an unparsable
/// `<customProperties>` child counting as one.
std::size_t unwritten_custom_properties(const WorksheetRawExtensions& children);

}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_CUSTOM_PROPERTY_RECORDS_H_
