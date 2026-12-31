//
// Implementation of text_runs.h.

#include "io/text_runs.h"

#include <algorithm>
#include <cstddef>
#include <utility>

#include "io/styles_reader.h"
#include "io/styles_writer.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "styles.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace io {

Expected<std::vector<TextRun>, Error> read_text_runs(const pugi::xml_node& node) {
  std::vector<TextRun> runs;
  if (!node.child("r")) {
    return runs;
  }
  if (pugi::xml_node t = node.child("t")) {
    TextRun& lead = runs.emplace_back();
    for (; t; t = t.next_sibling("t")) {
      AppendOoxmlTextUnescaped(lead.text, t.text().get());
    }
  }
  for (pugi::xml_node r = node.child("r"); r; r = r.next_sibling("r")) {
    TextRun& run = runs.emplace_back();
    (void)append_rich_text(r, run.text);
    if (const pugi::xml_node props = r.child("rPr")) {
      ASSIGN_OR_RETURN(run.font, read_font(props));
    }
  }
  return runs;
}

void append_text_runs(std::string& out, const std::vector<TextRun>& runs) {
  for (const TextRun& run : runs) {
    out.append("<r>");
    if (run.font) {
      append_run_properties(out, *run.font);
    }
    append_xml_text_element(out, "t", run.text);
    out.append("</r>");
  }
}

std::vector<TextRun> normalized_item_runs(std::vector<TextRun> runs) {
  runs.erase(std::remove_if(runs.begin(), runs.end(), [](const TextRun& run) { return run.text.empty(); }), runs.end());
  if (runs.size() == 1U && !runs.front().font) {
    runs.clear();
  }
  return runs;
}

std::vector<TextRun> read_item_runs(const pugi::xml_node& item) {
  Expected<std::vector<TextRun>, Error> runs = read_text_runs(item);
  return runs ? normalized_item_runs(std::move(runs.value())) : std::vector<TextRun>();
}

std::vector<TextRun> cell_format_runs(std::vector<TextRun> runs, const Workbook& wb, std::uint32_t xf_index) {
  const StylesTable& styles = wb.styles();
  for (std::size_t i = 1; i < runs.size(); ++i) {
    if (!runs[i].font && xf_index < styles.cell_xfs.size()) {
      const std::size_t font = styles.cell_xfs[xf_index].font_index;
      if (font < styles.fonts.size()) {
        runs[i].font = styles.fonts[font];
      }
    }
  }
  return runs;
}

}  // namespace io
}  // namespace formulon
