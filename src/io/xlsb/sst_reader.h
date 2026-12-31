//
// MS-XLSB shared-string table decoding: `xl/sharedStrings.bin` (`BrtSSTItem`
// `RichStr` entries) into workbook-lifetime text plus each entry's phonetic
// guide. The counterpart of `io/xlsb/sst_writer.h`.

#ifndef FORMULON_IO_XLSB_SST_READER_H_
#define FORMULON_IO_XLSB_SST_READER_H_

#include <cstdint>
#include <deque>
#include <string>
#include <vector>

#include "io/sst_reader.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace xlsb {

/// Decodes `xl/sharedStrings.bin` into the table `read_shared_strings`
/// yields for `xl/sharedStrings.xml`, appending each payload into
/// `text_storage` so cells can take non-owning views. An item whose
/// phonetic flag is set counts as carrying a `<phoneticPr>`: the record
/// stores the properties whenever it stores a guide. A run's font index
/// resolves through `fonts`, the styles part's table.
Expected<SharedStringTable, Error> DecodeSharedStringsBin(const std::vector<std::uint8_t>& body,
                                                          const std::vector<FontRecord>& fonts,
                                                          std::deque<std::string>& text_storage);

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_SST_READER_H_
