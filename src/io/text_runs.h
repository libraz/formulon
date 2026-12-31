//
// The `<r>` runs of a note, a string item (`<si>`) or an inline string (`<is>`).

#ifndef FORMULON_IO_TEXT_RUNS_H_
#define FORMULON_IO_TEXT_RUNS_H_

#include <cstdint>
#include <string>
#include <vector>

#include "text_run.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace pugi {
class xml_node;
}  // namespace pugi

namespace formulon {
class Workbook;
namespace io {

/// The runs of `node`, each with its `<rPr>` font when it states one; empty without an `<r>` child. A direct `<t>`
/// ahead of them is a run without a font. Fails as `read_font` does.
Expected<std::vector<TextRun>, Error> read_text_runs(const pugi::xml_node& node);

/// Appends one `<r>` per run.
void append_text_runs(std::string& out, const std::vector<TextRun>& runs);

/// `runs` as a string item keeps them: a run without text is left out, and a text whose only run states no font is
/// plain, which is the empty list.
std::vector<TextRun> normalized_item_runs(std::vector<TextRun> runs);

/// `read_text_runs` normalised for a string item. An item with a run font that cannot be read keeps its text alone.
std::vector<TextRun> read_item_runs(const pugi::xml_node& item);

/// The runs a cell formatted by `xf_index` shows for a string item's `runs`: Excel gives each run behind the first
/// that states no font the cell's own on load, and leaves the first one without.
std::vector<TextRun> cell_format_runs(std::vector<TextRun> runs, const Workbook& wb, std::uint32_t xf_index);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_TEXT_RUNS_H_
