//
// `xl/metadata.bin` — the cell-metadata part Excel pairs with the
// `BrtCellMeta` record it writes ahead of a spilled dynamic-array anchor.
//
// The part declares a table of metadata types (one of which is the
// dynamic-array type, named `XLDAPR`) followed by a table of cell-metadata
// entries, each naming one or more of those types. A worksheet's
// `BrtCellMeta` record carries the 1-based index of an entry in that second
// table, so the anchor and the part must agree on the numbering: an index
// that dangles past the table, or that resolves to a non-dynamic-array entry,
// makes Excel repair the file on open.
//
// Two sources of the part exist. `build_metadata_bin` generates one holding
// the XLDAPR entry dynamic-array anchors name and the XLRICHVALUE blocks rich
// errors name, used when the source package brought no metadata part of its
// own. Otherwise a retained passthrough `xl/metadata.bin` ships verbatim, and
// the index is resolved through its model with `xldapr_cell_metadata_index`.
//
// Design references:
//   * [MS-XLSB] 2.1.7.32 (Metadata part), 2.4.x (BrtMdtinfo / BrtMdb)

#ifndef FORMULON_IO_XLSB_METADATA_BIN_H_
#define FORMULON_IO_XLSB_METADATA_BIN_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <vector>

#include "io/metadata_xml.h"
#include "io/zip_reader.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Builds the metadata stream in the record sequence Excel writes: the XLDAPR
/// type and its one cell-metadata entry when `dynamic_arrays` (so a
/// `BrtCellMeta` naming this part always uses index 1), then the XLRICHVALUE
/// type with `rich_values` future-metadata blocks and as many value-metadata
/// entries, `BrtValueMeta` n naming block n - 1.
std::vector<std::uint8_t> build_metadata_bin(bool dynamic_arrays, std::size_t rich_values, bool rich_first = false);

/// The metadata stream for `model`, in the record sequence Excel writes.
std::vector<std::uint8_t> serialize_metadata_bin(const MetadataModel& model);

/// The metadata stream as a model, or nullopt when its structure is malformed:
/// a record cut short, a section out of order or not closed, a repeated entry
/// list, an entry count or pair count that disagrees, or a rich-value entry
/// naming no block. A type other than XLDAPR and XLRICHVALUE is kept opaque
/// with its two words; any other section or block shape is noted in
/// `unmodelled`. The flag words of the two known types and FRT versions are not
/// modelled, so a stream is reproduced only when `serialize_metadata_bin` of
/// the result equals its bytes.
std::optional<MetadataModel> parse_metadata_bin_model(ByteSpan bytes);

/// What `xl/metadata.bin` says about rich values, as `parse_metadata_xml`
/// reports for `xl/metadata.xml`: consumable only when every record is one
/// Excel writes for the XLDAPR (standard block only) and XLRICHVALUE types and
/// every block resolves. A rich-value block whose first word is
/// non-zero belongs to another set, which is not consumable.
RichValueMetadata parse_metadata_bin(ByteSpan bytes);

/// `dynamic_array_cell_entry` of the stream's model, the `ifmd` a dynamic-array
/// cell's `BrtCellMeta` holds; 0 when the model refuses the stream, which the
/// writer answers by emitting no `BrtCellMeta` at all.
std::uint32_t xldapr_cell_metadata_index(ByteSpan bytes);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_METADATA_BIN_H_
