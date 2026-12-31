//
// What the encoders of a sheet's retained children share.

#ifndef FORMULON_IO_XLSB_RAW_CHILD_RECORDS_H_
#define FORMULON_IO_XLSB_RAW_CHILD_RECORDS_H_

#include <cstddef>

#include "pugixml.hpp"
#include "sheet_passthrough.h"
#include "utils/function_ref.h"

namespace formulon::io::xlsb {

/// Calls `encode` with each node inside the retained `<name>` children, in order; it returns false for one it cannot
/// write. Returns how many those are, an unparsable child counting as one.
std::size_t encode_raw_children(const WorksheetRawExtensions& children, const char* name,
                                FunctionRef<bool(const pugi::xml_node&)> encode);

}  // namespace formulon::io::xlsb

#endif  // FORMULON_IO_XLSB_RAW_CHILD_RECORDS_H_
