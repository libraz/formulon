#include "drawing/shape_default_names.h"

#include <algorithm>

#include "new_workbook_defaults.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace {

// The locale word of the shape, or nullptr when it takes `Shape <id>`.
const char* shape_word(const NewWorkbookDefaults& row, std::string_view prst, bool connector, bool text_box) {
  if (text_box) {
    return row.text_box_word;
  }
  if (!connector) {
    return nullptr;
  }
  if (prst == "straightConnector1") {
    return row.straight_arrow_connector_word;
  }
  if (prst == "line") {
    return row.straight_connector_word;
  }
  if (strings::starts_with(prst, "bentConnector")) {
    return row.elbow_connector_word;
  }
  if (strings::starts_with(prst, "curvedConnector")) {
    return row.curved_connector_word;
  }
  return nullptr;
}

bool is_word_and_number(std::string_view name, const char* word) {
  if (word == nullptr) {
    return false;
  }
  const std::string_view w(word);
  if (name.size() <= w.size() + 1U || !strings::starts_with(name, w) || name[w.size()] != ' ') {
    return false;
  }
  const std::string_view digits = name.substr(w.size() + 1U);
  return std::all_of(digits.begin(), digits.end(), strings::is_ascii_digit);
}

}  // namespace

std::string default_shape_name(const Workbook& wb, std::string_view prst, bool connector, bool text_box,
                               std::uint32_t id) {
  const char* word = shape_word(new_workbook_defaults(wb.excel_profile().locale), prst, connector, text_box);
  return word == nullptr ? "Shape " + std::to_string(id) : std::string(word) + " " + std::to_string(id - 1U);
}

std::optional<std::string> renumbered_default_shape_name(const Workbook& wb, std::string_view prst, bool connector,
                                                         bool text_box, std::string_view name, std::uint32_t new_id) {
  const NewWorkbookDefaults& local = new_workbook_defaults(wb.excel_profile().locale);
  const NewWorkbookDefaults& english = new_workbook_defaults(ExcelLocale::kEnUS);
  if (!is_word_and_number(name, shape_word(local, prst, connector, text_box)) &&
      !is_word_and_number(name, shape_word(english, prst, connector, text_box))) {
    return std::nullopt;
  }
  return default_shape_name(wb, prst, connector, text_box, new_id);
}

}  // namespace formulon
