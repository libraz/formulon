// Future-record containers in a worksheet tail: the wrapper around a new one and where it goes.

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <vector>

#include "io/xlsb/cf_x14_link.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"

namespace formulon {
namespace io {
namespace xlsb {

std::vector<std::uint8_t> frt_container_block(const std::vector<FramedRecord>& recs, std::uint16_t open,
                                              std::uint16_t close, const std::vector<std::uint8_t>& body) {
  std::vector<std::uint8_t> block;
  const bool has_print = std::any_of(recs.begin(), recs.end(), [](const FramedRecord& r) {
    return r.type == kBrtPrintOptions || r.type == kBrtMargins || r.type == kBrtPageSetup;
  });
  if (!has_print) {
    const std::array<std::uint8_t, 2> default_print_options = {0x10, 0x00};
    emit_record(block, kBrtPrintOptions, ByteSpan{default_print_options.data(), default_print_options.size()});
  }
  emit_frt_begin(block, kFrtVersionWord);
  emit_empty_record(block, open);
  block.insert(block.end(), body.begin(), body.end());
  emit_empty_record(block, close);
  emit_empty_record(block, kFrtEnd);
  return block;
}

std::size_t frt_container_insertion_point(const std::vector<FramedRecord>& recs, std::size_t size,
                                          std::initializer_list<std::uint16_t> earlier) {
  for (std::size_t i = 0; i < recs.size(); ++i) {
    if (recs[i].type != kFrtBegin) {
      continue;
    }
    const bool opens_earlier =
        i + 1U < recs.size() && std::find(earlier.begin(), earlier.end(), recs[i + 1U].type) != earlier.end();
    if (!opens_earlier) {
      return recs[i].begin;
    }
    while (i + 1U < recs.size() && recs[i].type != kFrtEnd) {
      ++i;
    }
  }
  if (recs.size() >= 3U && recs[recs.size() - 3U].type == kAcBegin && recs.back().type == kAcEnd) {
    return recs[recs.size() - 3U].begin;
  }
  return size;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
