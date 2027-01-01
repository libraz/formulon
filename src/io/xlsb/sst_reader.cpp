#include "io/xlsb/sst_reader.h"

#include <cstdint>
#include <deque>
#include <string>
#include <utility>
#include <vector>

#include "io/sst_reader.h"
#include "io/text_runs.h"
#include "io/xlsb/record.h"
#include "io/xlsb/rich_str.h"
#include "io/xlsb/run_fonts.h"
#include "utils/expected.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace xlsb {

Expected<SharedStringTable, Error> DecodeSharedStringsBin(const std::vector<std::uint8_t>& body,
                                                          const std::vector<FontRecord>& fonts,
                                                          std::deque<std::string>& text_storage) {
  SharedStringTable table;
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    if (rec.type != static_cast<std::uint16_t>(XlsbRecordType::BrtSSTItem)) {
      continue;
    }
    RETURN_IF_ERROR(table.check_room_for_entry());
    // BrtSSTItem ([MS-XLSB] §2.4.293) is a `RichStr`.
    ByteSpan p = rec.payload;
    ASSIGN_OR_RETURN(RichStr item, read_rich_str(p));
    table.format_for_entries.push_back(normalized_item_runs(text_runs_of(item, fonts)));
    text_storage.push_back(std::move(item.text));
    table.entries.push_back(text_storage.back());
    table.phonetic_for_entries.push_back(std::move(item.phonetic));
    table.phonetic_props_for_entries.push_back(item.phonetic_props);
    table.phonetic_pr_present_for_entries.push_back(item.phonetic_present);
  }
  return table;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
