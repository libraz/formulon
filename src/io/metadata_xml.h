//
// The value- and cell-metadata part as rich values and dynamic arrays use it:
// `MetadataModel` is what both `xl/metadata.xml` and `xl/metadata.bin` are
// built from and parsed into; this file holds the XML side.

#ifndef FORMULON_IO_METADATA_XML_H_
#define FORMULON_IO_METADATA_XML_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

namespace formulon {
namespace io {

/// `xl/metadata.xml` listing XLDAPR when `dynamic_arrays` and XLRICHVALUE
/// with `rich_values` blocks when non-zero, as Excel writes it; `rich_first` puts
/// XLRICHVALUE before XLDAPR.
std::string build_metadata_xml(bool dynamic_arrays, std::size_t rich_values, bool rich_first = false);

/// What the metadata part says about rich values.
struct RichValueMetadata {
  /// Its types are XLDAPR (the standard block only) and XLRICHVALUE, and
  /// every block resolves.
  bool consumable = false;
  /// Per `vm` - 1, the rich value index.
  std::vector<std::uint32_t> vm_rv;
  /// Why the part is not consumable, when `parse_metadata_xml` can name it.
  std::string_view fallback_reason;
  /// The value-metadata entries, consumable or not; nullopt when the part is malformed.
  std::optional<std::size_t> value_entries;
};

RichValueMetadata parse_metadata_xml(const std::vector<std::uint8_t>& metadata_xml);

/// Names of the dynamic-array and rich-value metadata types.
constexpr std::string_view kDynamicArrayMetadataType = "XLDAPR";
constexpr std::string_view kRichValueMetadataType = "XLRICHVALUE";

/// One cell- or value-metadata entry: a 1-based type ordinal and an id.
struct MetadataEntry {
  std::uint32_t type = 0;
  std::uint32_t id = 0;
};

/// A metadata type other than XLDAPR and XLRICHVALUE (XLMDX, say), kept so the
/// ordinals after it resolve and a save writes it back.
struct OpaqueMetadataType {
  std::uint32_t ordinal = 0;  ///< 1-based, among every type
  std::string name;
  /// The `<metadataType>` attributes after `name`, in source order.
  std::vector<std::pair<std::string, std::string>> attributes;
  std::uint32_t flags = 0;                  ///< `BrtMdtinfo`'s flag word
  std::uint32_t min_supported_version = 0;  ///< `BrtMdtinfo`'s second word
};

/// The metadata part as rich errors use it, in either format: both
/// `xl/metadata.xml` and `xl/metadata.bin` are built from and parsed into it.
struct MetadataModel {
  std::uint32_t type_count = 0;
  std::uint32_t dynamic_type = 0;          ///< 1-based ordinal of XLDAPR, 0 when absent
  std::uint32_t rich_type = 0;             ///< 1-based ordinal of XLRICHVALUE, 0 when absent
  std::size_t dynamic_blocks = 0;          ///< standard XLDAPR future-metadata blocks
  std::vector<std::uint32_t> rich_blocks;  ///< per XLRICHVALUE block, its rich value index
  std::vector<MetadataEntry> cell_entries;
  std::vector<MetadataEntry> value_entries;
  std::vector<OpaqueMetadataType> opaque_types;  ///< by ordinal
  /// The fallback reason for a section, block or entry shape the model does not
  /// carry (MDX metadata, metadata strings, another future-metadata type, a
  /// multi-pair entry); empty when it carries the whole part. Such a part is
  /// never consumable, and serialising its model does not reproduce it.
  std::string_view unmodelled;
};

/// The part Excel writes: XLDAPR with its block and one cell entry when
/// `dynamic_arrays`, then XLRICHVALUE with `rich_values` blocks and as many
/// value entries, entry n naming block n; `rich_first` swaps the two types.
MetadataModel metadata_model(bool dynamic_arrays, std::size_t rich_values, bool rich_first = false);

/// Declares type `name` at the next ordinal; false for an unknown or repeated name.
bool add_metadata_type(MetadataModel& model, std::string_view name);

/// Consumable when the part declares no opaque type, holds nothing unmodelled,
/// every cell entry names XLDAPR id 0 and every value entry an XLRICHVALUE
/// block; `vm_rv` follows the value entries, which are counted either way.
RichValueMetadata resolve_metadata(const MetadataModel& model);

/// The 1-based cell-metadata entry naming XLDAPR, which a dynamic-array cell's
/// `cm=` holds; 0 when there is none.
std::uint32_t dynamic_array_cell_entry(const MetadataModel& model);

bool operator==(const OpaqueMetadataType& a, const OpaqueMetadataType& b) noexcept;
bool operator==(const MetadataEntry& a, const MetadataEntry& b) noexcept;
bool operator==(const MetadataModel& a, const MetadataModel& b) noexcept;

/// `xl/metadata.xml` as a model, or nullopt when its structure is malformed: a
/// count that disagrees, a repeated entry list, an entry without its type and
/// id, or a rich-value entry naming no block. A type other than XLDAPR and
/// XLRICHVALUE is kept opaque and any other section is noted in `unmodelled`.
/// Attributes the model has no field for are ignored, so a part is reproduced
/// only when `serialize_metadata_xml` of the result equals its bytes.
std::optional<MetadataModel> parse_metadata_xml_model(const std::vector<std::uint8_t>& metadata_xml);

/// `xl/metadata.xml` for `model`, in the layout Excel writes.
std::string serialize_metadata_xml(const MetadataModel& model);

/// `dynamic_array_cell_entry` of `xl/metadata.xml`'s model; 0 when the model
/// refuses the part.
std::uint32_t xldapr_cell_metadata_index(const std::vector<std::uint8_t>& metadata_xml);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_METADATA_XML_H_
