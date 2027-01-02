//
// Implementation of the OOXML shared-string table builder and writer.

#include "io/ooxml/shared_strings_writer.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "io/ooxml/emission_plan.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_defs.h"
#include "io/phonetic_pr.h"
#include "io/text_runs.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "phonetic.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {

std::string SharedStringKey(std::string_view text, const std::vector<PhoneticRun>& phonetic,
                            PhoneticProperties phonetic_props, bool phonetic_present,
                            const std::vector<TextRun>& format) {
  std::string key;
  key.reserve(text.size() + 32U + phonetic.size() * 16U);
  key.append(std::to_string(text.size()));
  key.push_back(':');
  key.append(text);
  // Length-prefix each run's kana for the same reason the surface text is
  // prefixed: without it, adjacent fields could be re-cut into the same
  // byte sequence and collide two distinct annotations onto one <si>.
  for (const PhoneticRun& run : phonetic) {
    key.push_back(';');
    key.append(std::to_string(run.sb));
    key.push_back(',');
    key.append(std::to_string(run.eb));
    key.push_back(',');
    key.append(std::to_string(run.text.size()));
    key.push_back(':');
    key.append(run.text);
  }
  // The block joins the key exactly when the writers emit it.
  if (!phonetic.empty() || phonetic_present) {
    key.push_back('|');
    key.append(std::to_string(phonetic_props.font_id));
    key.push_back(',');
    key.append(std::to_string(phonetic_props.type));
    key.push_back(',');
    key.append(std::to_string(phonetic_props.alignment));
    key.push_back(',');
    key.append(std::to_string((phonetic_props.font_id_present << 2U) | (phonetic_props.type_present << 1U) |
                              phonetic_props.alignment_present));
  }
  if (!format.empty()) {
    key.push_back('#');
    append_text_runs(key, format);
  }
  return key;
}

void AppendStringItemBody(std::string& out, std::string_view text, const std::vector<PhoneticRun>& phonetic,
                          PhoneticProperties phonetic_props, bool phonetic_present,
                          const std::vector<TextRun>& format) {
  if (format.empty()) {
    out.append("<t xml:space=\"preserve\">");
    AppendXmlEscaped(out, text);
    out.append("</t>");
  } else {
    append_text_runs(out, format);
  }
  append_phonetic_runs(out, phonetic, phonetic_props, phonetic_present);
}

std::uint32_t SharedStrings::intern(std::string_view text, const std::vector<PhoneticRun>& phonetic,
                                    PhoneticProperties phonetic_props, bool phonetic_present,
                                    const std::vector<TextRun>& format) {
  ++total_count_;
  std::string key = SharedStringKey(text, phonetic, phonetic_props, phonetic_present, format);
  const auto found = index_.find(key);
  if (found != index_.end()) {
    return found->second;
  }
  while (reserved_.count(static_cast<std::uint32_t>(entries_.size())) != 0U) {
    entries_.emplace_back();
  }
  const std::uint32_t index = static_cast<std::uint32_t>(entries_.size());
  entries_.push_back(SharedStringEntry{std::string(text), phonetic, phonetic_props, phonetic_present, format});
  index_.emplace(std::move(key), index);
  return index;
}

std::uint32_t SharedStrings::index_of(std::string_view text, const std::vector<PhoneticRun>& phonetic,
                                      PhoneticProperties phonetic_props, bool phonetic_present,
                                      const std::vector<TextRun>& format) const {
  const auto found = index_.find(SharedStringKey(text, phonetic, phonetic_props, phonetic_present, format));
  // `BuildSharedStrings` visits the same literal-cell set before any
  // worksheet is written, so this fallback is unreachable in normal use.
  // Keep the writer exception-free even if a future caller violates that
  // internal ordering contract.
  return found == index_.end() ? 0U : found->second;
}

void SharedStrings::reserve(std::uint32_t index) {
  ++total_count_;
  reserved_.insert(index);
}

Expected<void, Error> SharedStrings::check_room_for(std::size_t more) const {
  const std::uint64_t wanted = std::uint64_t{entries_.size()} + more;
  HeapBlocks blocks;
  if (wanted > entries_.capacity()) {
    blocks.add(std::max(std::uint64_t{2U} * entries_.capacity(), wanted) * sizeof(SharedStringEntry));
  }
  if (wanted > index_.bucket_count()) {
    blocks.add(std::max(std::uint64_t{2U} * index_.bucket_count(), wanted) * sizeof(void*));
  }
  return check_heap(blocks);
}

void SharedStrings::pin(std::uint32_t index, std::string_view text, const std::vector<PhoneticRun>& phonetic,
                        PhoneticProperties phonetic_props, bool phonetic_present, const std::vector<TextRun>& format) {
  ++total_count_;
  if (index < entries_.size() && !entries_[index].text.empty()) {
    return;
  }
  if (index >= entries_.size()) {
    entries_.resize(static_cast<std::size_t>(index) + 1U);
  }
  entries_[index] = SharedStringEntry{std::string(text), phonetic, phonetic_props, phonetic_present, format};
  index_.emplace(SharedStringKey(text, phonetic, phonetic_props, phonetic_present, format), index);
}

void PinOpaqueSheetStrings(const Workbook& workbook, const Sheet& sheet, SharedStrings& table) {
  const PassthroughPart* part = ooxml::find_passthrough_part(workbook, sheet.opaque_ooxml_part_path());
  if (part == nullptr) {
    return;
  }
  for (const PassthroughSharedString& named : part->shared_strings) {
    for (std::uint32_t k = 0; k < named.references; ++k) {
      if (named.resolved) {
        table.pin(named.index, named.text, named.phonetic, named.phonetic_props, named.phonetic_present, named.format);
      } else {
        table.reserve(named.index);
      }
    }
  }
}

Expected<SharedStrings, Error> BuildSharedStrings(const Workbook& workbook) {
  SharedStrings strings;
  for (std::size_t i = 0; i < workbook.sheet_count(); ++i) {
    if (IsKeptOpaqueSheet(workbook.sheet(i))) {
      PinOpaqueSheetStrings(workbook, workbook.sheet(i), strings);
    }
  }
  for (std::size_t i = 0; i < workbook.sheet_count(); ++i) {
    const Sheet& sheet = workbook.sheet(i);
    if (IsKeptOpaqueSheet(sheet)) {
      continue;
    }
    std::vector<std::uint32_t> rows;
    rows.reserve(sheet.rows().size());
    for (const auto& [row, cells] : sheet.rows()) {
      (void)cells;
      rows.push_back(row);
    }
    sort_ascending(rows);
    for (const std::uint32_t row : rows) {
      const auto row_it = sheet.rows().find(row);
      if (row_it == sheet.rows().end()) {
        continue;
      }
      const RowCells& cells = row_it->second;
      RETURN_IF_ERROR(strings.check_room_for(cells.stored_count()));
      for (const auto& [col, cell] : cells) {
        (void)col;
        if (cell.formula_text.empty() && cell.cached_value.is_text()) {
          strings.intern(cell.cached_value.as_text(), cell.phonetic_runs(), cell.phonetic_props, cell.phonetic_present,
                         cell.format_runs());
        }
      }
    }
  }
  return strings;
}

Expected<std::string, Error> WriteSharedStrings(const SharedStrings& strings) {
  std::string out;
  const std::size_t framing = 128U + strings.entries().size() * 32U;
  RETURN_IF_ERROR(check_heap({framing}));
  out.reserve(framing);
  out.append(kXmlDecl);
  out.append("<sst");
  append_xml_ns_decl(out, "", kNsSpreadsheetMl);
  out.append(" count=\"");
  out.append(std::to_string(strings.total_count()));
  out.append("\" uniqueCount=\"");
  out.append(std::to_string(strings.entries().size()));
  out.append("\">");
  for (const SharedStringEntry& entry : strings.entries()) {
    RETURN_IF_ERROR(check_room_to_append(out));
    out.append("<si>");
    AppendStringItemBody(out, entry.text, entry.phonetic, entry.phonetic_props, entry.phonetic_present, entry.format);
    out.append("</si>");
  }
  out.append("</sst>\n");
  return out;
}

}  // namespace io
}  // namespace formulon
