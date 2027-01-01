//
// Implementation of the shared-strings reader. See sst_reader.h for the
// public contract.
//
// The walker is intentionally conservative: it concatenates every `<t>`
// descendant of a given `<si>` (whether direct or under `<r>`) into the
// surface text and reports `kIoSheetCorrupt` when a `<si>` carries
// neither a direct `<t>` nor any `<r><t>` payload. The formatted runs land
// in `format_for_entries[i]`. Phonetic-guide subtrees (`<rPh>`) are walked
// separately and land in `phonetic_for_entries[i]` as one run per block,
// span offsets included, so PHONETIC() can surface the kana over the
// characters it actually covers.

#include "io/sst_reader.h"

#include <cstdint>
#include <deque>
#include <string>
#include <string_view>
#include <vector>

#include "io/ooxml_defs.h"
#include "io/text_runs.h"
#include "io/xml_utils.h"
#include "phonetic.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {

Expected<void, Error> SharedStringTable::check_room_for_entry() const {
  return check_heap({next_list_bytes(entries), next_list_bytes(phonetic_for_entries),
                     next_list_bytes(phonetic_props_for_entries), next_list_bytes(format_for_entries)});
}

Expected<SharedStringTable, Error> read_shared_strings(std::vector<std::uint8_t> sst_bytes,
                                                       std::deque<std::string>& text_storage) {
  // `doc` is a body local and `sst_bytes` a parameter, so the buffer the
  // DOM aliases is destroyed after the DOM that points into it.
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_xml_part_inplace(doc, sst_bytes, "sst_reader", "sharedStrings.xml", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("sst");
  if (!root) {
    return make_error(FormulonErrorCode::kIoXmlParse, "sharedStrings.xml: missing <sst> root",
                      "context=sst_reader part=xl/sharedStrings.xml");
  }

  SharedStringTable table;

  std::size_t index = 0;
  for (pugi::xml_node si = root.child("si"); si; si = si.next_sibling("si"), ++index) {
    RETURN_IF_ERROR(table.check_room_for_entry());
    text_storage.emplace_back();
    std::string& payload = text_storage.back();
    const std::size_t t_count = append_rich_text(si, payload);
    if (t_count == 0) {
      // No <t> descendant at all. Roll the placeholder back so
      // text_storage stays in sync with the (failing) result and report
      // the offending index in context. We deliberately error out rather
      // than silently storing "" because Excel never emits a <t>-less
      // <si>; a SST without any text payload is data loss waiting to
      // happen on the next write.
      text_storage.pop_back();
      std::string ctx("context=sst_reader part=xl/sharedStrings.xml index=");
      ctx.append(std::to_string(index));
      return make_error(FormulonErrorCode::kIoSheetCorrupt, "sharedStrings.xml: <si> with no <t> descendant",
                        std::move(ctx));
    }
    table.entries.emplace_back(payload);

    // Capture phonetic runs from any <rPh> children. These own their
    // kana rather than aliasing `text_storage`, so an unannotated entry
    // costs an empty vector and no allocation. The slot is pushed
    // unconditionally to keep the index alignment invariant
    // `phonetic_for_entries.size() == entries.size()`.
    table.phonetic_for_entries.emplace_back();
    append_phonetic_runs(si, table.phonetic_for_entries.back());
    table.phonetic_props_for_entries.push_back(read_phonetic_properties(si));
    table.phonetic_pr_present_for_entries.push_back(static_cast<bool>(si.child("phoneticPr")));
    table.format_for_entries.push_back(read_item_runs(si));
  }

  return table;
}

}  // namespace io
}  // namespace formulon
