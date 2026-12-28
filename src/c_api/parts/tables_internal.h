//
// Helper shared by the table entry points in tables.cpp and table_update.cpp.

#ifndef FORMULON_C_API_PARTS_TABLES_INTERNAL_H_
#define FORMULON_C_API_PARTS_TABLES_INTERNAL_H_

#include <string>

#include "c_api/formulon_c.h"

namespace formulon {
namespace c_api {
namespace parts {

/// The A1 `ref` of a table covering `rect`, which must be ordered and inside the grid.
fm_status_t table_ref_text(const fm_cell_rect_t& rect, const std::string& path, std::string* out);

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_TABLES_INTERNAL_H_
