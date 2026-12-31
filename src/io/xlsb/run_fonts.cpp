//
// Implementation of `io/xlsb/run_fonts.h`.

#include "io/xlsb/run_fonts.h"

#include <cstdint>
#include <limits>

#include "io/xlsb/styles_writer.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/text_ops.h"
#include "utils/utf8_length.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

std::string FontKey(const FontRecord& font) {
  std::vector<std::uint8_t> bytes;
  emit_font_record(bytes, font);
  return std::string(bytes.begin(), bytes.end());
}

}  // namespace

std::vector<TextRun> text_runs_of(const RichStr& str, const std::vector<FontRecord>& fonts) {
  std::vector<TextRun> out;
  if (str.runs.empty()) {
    return out;
  }
  if (str.runs.front().ich > 0U) {
    out.push_back(TextRun{utf16_substring(str.text, 0U, str.runs.front().ich), std::nullopt});
  }
  for (std::size_t i = 0; i < str.runs.size(); ++i) {
    const std::uint32_t start = str.runs[i].ich;
    const std::uint32_t end = i + 1U < str.runs.size() ? str.runs[i + 1U].ich : utf16_units_in(str.text);
    TextRun& run = out.emplace_back();
    run.text = utf16_substring(str.text, start, end > start ? end - start : 0U);
    if (str.runs[i].ifnt < fonts.size()) {
      run.font = fonts[str.runs[i].ifnt];
    }
  }
  return out;
}

std::vector<const std::vector<TextRun>*> workbook_text_runs(const Workbook& wb) {
  std::vector<const std::vector<TextRun>*> out;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const CellComment& note : wb.sheet(i).comments()) {
      out.push_back(&note.runs);
    }
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const std::vector<const std::vector<TextRun>*> cells = wb.sheet(i).cell_format_runs();
    out.insert(out.end(), cells.begin(), cells.end());
  }
  return out;
}

RunFonts::RunFonts(const std::vector<FontRecord>& table, const std::vector<const std::vector<TextRun>*>& runs) {
  for (std::size_t i = 0; i < table.size(); ++i) {
    index_.emplace(FontKey(table[i]), i);
  }
  for (const std::vector<TextRun>* list : runs) {
    for (const TextRun& run : *list) {
      if (run.font && index_.emplace(FontKey(*run.font), table.size() + appended_.size()).second) {
        appended_.push_back(*run.font);
      }
    }
  }
}

std::size_t RunFonts::index_of(const std::optional<FontRecord>& font) const {
  if (!font) {
    return 0U;
  }
  const auto found = index_.find(FontKey(*font));
  return found == index_.end() ? 0U : found->second;
}

std::optional<std::vector<StrRun>> RunFonts::entries_of(const std::vector<TextRun>& runs) const {
  constexpr std::uint16_t kFieldMax = std::numeric_limits<std::uint16_t>::max();
  std::vector<StrRun> out;
  std::uint32_t at = 0;
  for (const TextRun& run : runs) {
    const std::size_t font = index_of(run.font);
    if (at > kFieldMax || font > kFieldMax) {
      return std::nullopt;
    }
    out.push_back(StrRun{static_cast<std::uint16_t>(at), static_cast<std::uint16_t>(font)});
    at += utf16_units_in(run.text);
  }
  return out;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
