//
// What the encoders of a sheet's retained children share.

#ifndef FORMULON_IO_XLSB_RAW_CHILD_RECORDS_H_
#define FORMULON_IO_XLSB_RAW_CHILD_RECORDS_H_

#include <cstddef>
#include <optional>

#include "io/zip_reader.h"
#include "merge_range.h"
#include "pugixml.hpp"
#include "sheet_passthrough.h"
#include "utils/function_ref.h"

namespace formulon::io::xlsb {

/// Calls `encode` with each node inside the retained `<name>` children, in order; it returns false for one it cannot
/// write. Returns how many those are, an unparsable child counting as one.
std::size_t encode_raw_children(const WorksheetRawExtensions& children, const char* name,
                                FunctionRef<bool(const pugi::xml_node&)> encode);

/// Reads the RfX of a record that names one range or none: a range on the grid when `has_range`, else the rectangle
/// past the grid that stands for none. Nullopt for any other rectangle.
std::optional<MergeRange> read_range_or_none(ByteSpan& cursor, bool has_range);

/// The rectangle `read_range_or_none` reads for a node: the one range `attr` states, none when it is absent. Nullopt
/// when `attr` states anything else.
std::optional<MergeRange> parse_range_or_none(const pugi::xml_node& node, const char* attr);

}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_RAW_CHILD_RECORDS_H_
