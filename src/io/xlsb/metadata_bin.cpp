#include "io/xlsb/metadata_bin.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "io/rich_values.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// Record ids of the metadata part ([MS-XLSB] 2.4.x). They live in their own
// dispatch space rather than in `XlsbRecordType`, which enumerates the
// worksheet / workbook / styles records the reader consumes.
constexpr std::uint16_t kBrtBeginMetadata = 332;
constexpr std::uint16_t kBrtEndMetadata = 333;
constexpr std::uint16_t kBrtBeginEsmdtinfo = 334;  // Opens the metadata-type table.
constexpr std::uint16_t kBrtMdtinfo = 335;         // One metadata type.
constexpr std::uint16_t kBrtEndEsmdtinfo = 336;
constexpr std::uint16_t kBrtBeginEsfmd = 337;  // Opens the cell-metadata table.
constexpr std::uint16_t kBrtEndEsfmd = 338;
constexpr std::uint16_t kBrtBeginEsfmdInfo = 339;
constexpr std::uint16_t kBrtEndEsfmdInfo = 340;
constexpr std::uint16_t kBrtMdb = 51;  // One cell-metadata entry.
constexpr std::uint16_t kBrtBeginExt = 52;
constexpr std::uint16_t kBrtEndExt = 53;
constexpr std::uint16_t kBrtBeginDynamicArrayExt = 4096;
constexpr std::uint16_t kBrtDynamicArrayProperties = 4097;
constexpr std::uint16_t kBrtBeginRichValueExt = 5002;
constexpr std::uint16_t kBrtRichValueBlock = 5003;

// Flag words of the two type records, and the second word both share.
constexpr std::uint32_t kDynamicArrayTypeFlags = 0xD86AC0B0U;
constexpr std::uint32_t kRichValueTypeFlags = 0x986AC0B0U;
constexpr std::uint32_t kTypeFlagsHigh = 0x0001D4C0U;

// The first word of a future-metadata block's `BrtFrtBegin` payload names the
// feature version; it differs between the two types.
constexpr std::uint32_t kDynamicArrayFrtVersion = 0x00020002U;
constexpr std::uint32_t kRichValueFrtVersion = 0x00020001U;

// The `BrtBeginEsfmd` second word: 1 opens the cell-metadata list, 0 the
// value-metadata list.
constexpr std::uint32_t kCellMetadataList = 1U;
constexpr std::uint32_t kValueMetadataList = 0U;

}  // namespace

std::vector<std::uint8_t> build_metadata_bin(bool dynamic_arrays, std::size_t rich_values, bool rich_first) {
  return serialize_metadata_bin(metadata_model(dynamic_arrays, rich_values, rich_first));
}

std::vector<std::uint8_t> serialize_metadata_bin(const MetadataModel& model) {
  std::vector<std::uint8_t> out;
  std::vector<std::uint8_t> payload;
  emit_record(out, kBrtBeginMetadata, ByteSpan{});

  emit_u32(payload, model.type_count);
  emit_record(out, kBrtBeginEsmdtinfo, payload);
  auto opaque = model.opaque_types.begin();
  for (std::uint32_t t = 1; t <= model.type_count; ++t) {
    payload.clear();
    if (opaque != model.opaque_types.end() && opaque->ordinal == t) {
      emit_u32(payload, opaque->flags);
      emit_u32(payload, opaque->min_supported_version);
      emit_xlwidestring(payload, opaque->name);
      ++opaque;
    } else {
      const bool dynamic = t == model.dynamic_type;
      emit_u32(payload, dynamic ? kDynamicArrayTypeFlags : kRichValueTypeFlags);
      emit_u32(payload, kTypeFlagsHigh);
      emit_xlwidestring(payload, dynamic ? kDynamicArrayMetadataType : kRichValueMetadataType);
    }
    emit_record(out, kBrtMdtinfo, payload);
  }
  emit_record(out, kBrtEndEsmdtinfo, ByteSpan{});

  const auto begin_future = [&](std::size_t blocks, std::string_view name) {
    payload.clear();
    emit_u32(payload, static_cast<std::uint32_t>(blocks));
    emit_xlwidestring(payload, name);
    emit_record(out, kBrtBeginEsfmdInfo, payload);
  };
  const auto begin_block = [&](std::uint32_t frt_version) {
    emit_record(out, kBrtBeginExt, ByteSpan{});
    emit_frt_begin(out, frt_version);
  };
  const auto end_block = [&]() {
    emit_record(out, kFrtEnd, ByteSpan{});
    emit_record(out, kBrtEndExt, ByteSpan{});
  };
  const auto emit_dynamic = [&]() {
    if (model.dynamic_blocks != 0U) {
      begin_future(model.dynamic_blocks, kDynamicArrayMetadataType);
      for (std::size_t i = 0; i < model.dynamic_blocks; ++i) {
        begin_block(kDynamicArrayFrtVersion);
        emit_record(out, kBrtBeginDynamicArrayExt, ByteSpan{});
        payload.clear();
        emit_u16(payload, 1U);
        emit_record(out, kBrtDynamicArrayProperties, payload);
        end_block();
      }
      emit_record(out, kBrtEndEsfmdInfo, ByteSpan{});
    }
  };
  const auto emit_rich = [&]() {
    if (!model.rich_blocks.empty()) {
      begin_future(model.rich_blocks.size(), kRichValueMetadataType);
      for (const std::uint32_t rv : model.rich_blocks) {
        begin_block(kRichValueFrtVersion);
        emit_record(out, kBrtBeginRichValueExt, ByteSpan{});
        payload.clear();
        emit_u32(payload, 0U);
        emit_u32(payload, rv);
        emit_record(out, kBrtRichValueBlock, payload);
        end_block();
      }
      emit_record(out, kBrtEndEsfmdInfo, ByteSpan{});
    }
  };

  // Future-metadata blocks follow the type order.
  if (model.rich_type != 0U && model.rich_type < model.dynamic_type) {
    emit_rich();
    emit_dynamic();
  } else {
    emit_dynamic();
    emit_rich();
  }

  const auto emit_list = [&](const std::vector<MetadataEntry>& entries, std::uint32_t list) {
    if (entries.empty()) {
      return;
    }
    payload.clear();
    emit_u32(payload, static_cast<std::uint32_t>(entries.size()));
    emit_u32(payload, list);
    emit_record(out, kBrtBeginEsfmd, payload);
    for (const MetadataEntry& e : entries) {
      payload.clear();
      emit_u32(payload, 1U);  // One (type, id) pair follows.
      emit_u32(payload, e.type);
      emit_u32(payload, e.id);
      emit_record(out, kBrtMdb, payload);
    }
    emit_record(out, kBrtEndEsfmd, ByteSpan{});
  };
  emit_list(model.cell_entries, kCellMetadataList);
  emit_list(model.value_entries, kValueMetadataList);
  emit_record(out, kBrtEndMetadata, ByteSpan{});
  return out;
}

RichValueMetadata parse_metadata_bin(ByteSpan bytes) {
  const std::optional<MetadataModel> model = parse_metadata_bin_model(bytes);
  return model.has_value() ? resolve_metadata(*model) : RichValueMetadata{};
}

std::optional<MetadataModel> parse_metadata_bin_model(ByteSpan bytes) {
  std::vector<XlsbRecord> records;
  for (ByteSpan cursor = bytes; cursor.size > 0U;) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return std::nullopt;
    }
    records.push_back(record_or.value());
  }
  std::size_t at = 0;
  const auto take = [&](std::uint16_t type) -> const XlsbRecord* {
    return at < records.size() && records[at].type == type ? &records[at++] : nullptr;
  };
  const auto next_is = [&](std::uint16_t type) { return at < records.size() && records[at].type == type; };
  MetadataModel model;
  const auto unmodelled = [&model]() {
    if (model.unmodelled.empty()) {
      model.unmodelled = kRichFallbackMetadataBlock;
    }
  };

  if (take(kBrtBeginMetadata) == nullptr) {
    return std::nullopt;
  }
  const XlsbRecord* types = take(kBrtBeginEsmdtinfo);
  if (types == nullptr) {
    return std::nullopt;
  }
  ByteSpan payload = types->payload;
  const auto type_count = read_u32(payload);
  if (!type_count) {
    return std::nullopt;
  }
  for (std::uint32_t i = 1; i <= type_count.value(); ++i) {
    const XlsbRecord* type = take(kBrtMdtinfo);
    if (type == nullptr) {
      return std::nullopt;
    }
    payload = type->payload;
    const auto low = read_u32(payload);
    const auto high = read_u32(payload);
    const auto name = read_xlwidestring(payload);
    if (!low || !high || !name || name.value().empty()) {
      return std::nullopt;
    }
    if (name.value() == kDynamicArrayMetadataType || name.value() == kRichValueMetadataType) {
      if (!add_metadata_type(model, name.value())) {
        return std::nullopt;
      }
      continue;
    }
    model.opaque_types.push_back({++model.type_count, name.value(), {}, low.value(), high.value()});
  }
  if (take(kBrtEndEsmdtinfo) == nullptr) {
    return std::nullopt;
  }

  bool cell_list_seen = false;
  bool value_list_seen = false;
  while (!next_is(kBrtEndMetadata)) {
    if (at == records.size()) {
      return std::nullopt;
    }
    if (next_is(kBrtBeginEsfmdInfo)) {
      payload = take(kBrtBeginEsfmdInfo)->payload;
      const auto blocks = read_u32(payload);
      const auto name = read_xlwidestring(payload);
      if (!blocks || !name) {
        return std::nullopt;
      }
      const bool dynamic = name.value() == kDynamicArrayMetadataType;
      const bool rich = name.value() == kRichValueMetadataType;
      const bool modelled = dynamic ? model.dynamic_type != 0U && model.dynamic_blocks == 0U && blocks.value() == 1U
                                    : rich && model.rich_type != 0U && model.rich_blocks.empty();
      if (!modelled) {
        unmodelled();
      }
      for (std::uint32_t b = 0; b < blocks.value(); ++b) {
        if (take(kBrtBeginExt) == nullptr || take(kFrtBegin) == nullptr) {
          return std::nullopt;
        }
        const std::size_t first = at;
        while (at < records.size() && records[at].type != kFrtEnd) {
          ++at;
        }
        const std::size_t body = at - first;
        if (take(kFrtEnd) == nullptr || take(kBrtEndExt) == nullptr) {
          return std::nullopt;
        }
        if (dynamic) {
          ByteSpan properties = body == 2U ? records[first + 1U].payload : ByteSpan{};
          const auto flags = read_u16(properties);
          if (body == 2U && records[first].type == kBrtBeginDynamicArrayExt &&
              records[first + 1U].type == kBrtDynamicArrayProperties && flags && flags.value() == 1U &&
              properties.size == 0U) {
            model.dynamic_blocks += modelled ? 1U : 0U;
          } else {
            unmodelled();
          }
        } else if (rich) {
          // A block the model does not carry still holds its place, so later entries keep their ids.
          ByteSpan block = body == 2U ? records[first + 1U].payload : ByteSpan{};
          const auto set = read_u32(block);
          const auto index = read_u32(block);
          const bool shaped = body == 2U && records[first].type == kBrtBeginRichValueExt &&
                              records[first + 1U].type == kBrtRichValueBlock && set && index && block.size == 0U;
          if (!shaped || set.value() != 0U) {
            unmodelled();
          }
          model.rich_blocks.push_back(shaped ? index.value() : 0U);
        }
      }
      if (take(kBrtEndEsfmdInfo) == nullptr) {
        return std::nullopt;
      }
      continue;
    }
    if (next_is(kBrtBeginEsfmd)) {
      payload = take(kBrtBeginEsfmd)->payload;
      const auto entries = read_u32(payload);
      const auto list = read_u32(payload);
      if (!entries || !list) {
        return std::nullopt;
      }
      const bool cell = list.value() == kCellMetadataList;
      bool& seen = cell ? cell_list_seen : value_list_seen;
      if ((!cell && list.value() != kValueMetadataList) || seen) {
        return std::nullopt;
      }
      seen = true;
      for (std::uint32_t e = 0; e < entries.value(); ++e) {
        const XlsbRecord* entry = take(kBrtMdb);
        if (entry == nullptr) {
          return std::nullopt;
        }
        payload = entry->payload;
        const auto pairs = read_u32(payload);
        if (!pairs || pairs.value() == 0U || payload.size != std::size_t{8} * pairs.value()) {
          return std::nullopt;
        }
        std::optional<MetadataEntry> kept;
        for (std::uint32_t p = 0; p < pairs.value(); ++p) {
          const std::uint32_t type = read_u32(payload).value();
          const std::uint32_t id = read_u32(payload).value();
          // An entry naming several types keeps its XLDAPR pair, else its first.
          if (!kept.has_value() || (cell && type == model.dynamic_type && model.dynamic_type != 0U)) {
            kept = MetadataEntry{type, id};
          }
        }
        if (pairs.value() != 1U) {
          unmodelled();
        }
        // A rich-value entry names a block declared before it.
        if (!cell && model.rich_type != 0U && kept->type == model.rich_type && kept->id >= model.rich_blocks.size()) {
          return std::nullopt;
        }
        (cell ? model.cell_entries : model.value_entries).push_back(*kept);
      }
      if (take(kBrtEndEsfmd) == nullptr) {
        return std::nullopt;
      }
      continue;
    }
    // A record that only belongs inside the sections above is out of place; any
    // other (MDX metadata, metadata strings) is a section the model does not carry.
    switch (records[at].type) {
      case kBrtBeginMetadata:
      case kBrtBeginEsmdtinfo:
      case kBrtMdtinfo:
      case kBrtEndEsmdtinfo:
      case kBrtEndEsfmd:
      case kBrtEndEsfmdInfo:
      case kBrtMdb:
        return std::nullopt;
      default:
        unmodelled();
        ++at;
    }
  }
  take(kBrtEndMetadata);
  if (at != records.size()) {
    return std::nullopt;
  }
  return model;
}

std::uint32_t xldapr_cell_metadata_index(ByteSpan bytes) {
  const std::optional<MetadataModel> model = parse_metadata_bin_model(bytes);
  return model.has_value() ? dynamic_array_cell_entry(*model) : 0U;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
