//
// The fonts of formatted runs: a note's or a string item's `RichStr` names them by index into the styles part's table.

#ifndef FORMULON_IO_XLSB_RUN_FONTS_H_
#define FORMULON_IO_XLSB_RUN_FONTS_H_

#include <cstddef>
#include <optional>
#include <string>
#include <unordered_map>
#include <vector>

#include "io/xlsb/rich_str.h"
#include "styles.h"
#include "text_run.h"

namespace formulon {
class Workbook;
namespace io {
namespace xlsb {

/// The formatted runs of `str`: text ahead of the first entry is a run without a font, and so is an entry whose index
/// lies outside `fonts`. Empty for a string without entries.
std::vector<TextRun> text_runs_of(const RichStr& str, const std::vector<FontRecord>& fonts);

/// The run lists of the workbook's notes, then of its cells, sheet by sheet.
std::vector<const std::vector<TextRun>*> workbook_text_runs(const Workbook& wb);

/// The font table index of each run's font: the table's own entries, then the run fonts it lacks, appended in run
/// order.
class RunFonts {
 public:
  /// Indexes `table` (the fonts the styles part writes) and appends the fonts of `runs` it lacks.
  RunFonts(const std::vector<FontRecord>& table, const std::vector<const std::vector<TextRun>*>& runs);

  /// The index `font` is written with; 0 for a run without a font.
  std::size_t index_of(const std::optional<FontRecord>& font) const;

  /// The StrRun entries of `runs`, one each; nullopt when a run starts, or its font sits, past the u16 fields.
  std::optional<std::vector<StrRun>> entries_of(const std::vector<TextRun>& runs) const;

  /// The fonts appended after the table.
  const std::vector<FontRecord>& appended() const noexcept { return appended_; }

 private:
  /// Each font's BrtFont bytes to its index; a font the table repeats keeps its first position.
  std::unordered_map<std::string, std::size_t> index_;
  std::vector<FontRecord> appended_;
};

}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_RUN_FONTS_H_
