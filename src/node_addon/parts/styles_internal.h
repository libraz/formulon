// Helpers shared by the style-pool, cell/table-style and theme bindings.

#ifndef FORMULON_NODE_ADDON_PARTS_STYLES_INTERNAL_H_
#define FORMULON_NODE_ADDON_PARTS_STYLES_INTERNAL_H_

#include <string>
#include <vector>

#include "node_addon/parts/workbook_class.h"

namespace formulon_node {
namespace detail {

/// A differential-format record and the strings it borrows.
struct DxfStorage {
  std::string number_format;
  std::vector<fm_gradient_stop_t> fill_stops;
  fm_dxf_t dxf{};
};

/// Reads a `DxfInput` record into `storage->dxf`.
void PullDxfRecord(CheckedSpecReader& reader, const Napi::Object& record, DxfStorage* storage);

/// Builds the `getCellXf` / `getCellStyleXf` record.
Napi::Object CellXfResultToJs(Napi::Env env, const fm_cell_xf_t& xf);

}  // namespace detail
}  // namespace formulon_node

#endif  // FORMULON_NODE_ADDON_PARTS_STYLES_INTERNAL_H_
