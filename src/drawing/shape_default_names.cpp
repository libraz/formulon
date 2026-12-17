#include "drawing/shape_default_names.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>

#include "io/ooxml/preset_geometry.h"
#include "new_workbook_defaults.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace {

/// Row value of a preset without a word in the table.
constexpr std::uint8_t kNoRow = 255U;

// @size-budget: 45 KB
#include "drawing/shape_default_name_table.inc"

// `bentConnector3` / `curvedConnector3` stand for their other variants in the table.
std::string_view table_preset(std::string_view prst) {
  if (prst == "bentConnector2" || prst == "bentConnector4" || prst == "bentConnector5") {
    return "bentConnector3";
  }
  if (prst == "curvedConnector2" || prst == "curvedConnector4" || prst == "curvedConnector5") {
    return "curvedConnector3";
  }
  return prst;
}

// The locale word of the shape, or nullptr when it takes `Shape <id>`.
const char* shape_word(ExcelLocale locale, std::string_view prst, bool text_box) {
  if (text_box) {
    return new_workbook_defaults(locale).text_box_word;
  }
  const std::optional<std::size_t> index = preset_geometry::index_of(table_preset(prst));
  if (!index.has_value() || kShapeNameRow[*index] == kNoRow) {
    return nullptr;
  }
  return kShapeNameWords + kShapeNameOffset[kShapeNameRow[*index]][static_cast<std::size_t>(locale)];
}

}  // namespace

bool is_word_and_number(std::string_view name, const char* word) {
  const std::string_view w = word == nullptr ? std::string_view() : std::string_view(word);
  if (w.empty() || name.size() <= w.size() + 1U || !strings::starts_with(name, w) || name[w.size()] != ' ') {
    return false;
  }
  const std::string_view digits = name.substr(w.size() + 1U);
  return std::all_of(digits.begin(), digits.end(), strings::is_ascii_digit);
}

std::string default_shape_name(const Workbook& wb, std::string_view prst, bool text_box, std::uint32_t id) {
  const char* word = shape_word(wb.excel_profile().locale, prst, text_box);
  return word == nullptr ? "Shape " + std::to_string(id) : std::string(word) + " " + std::to_string(id - 1U);
}

std::optional<std::string> renumbered_default_shape_name(const Workbook& wb, std::string_view prst, bool text_box,
                                                         std::string_view name, std::uint32_t new_id) {
  if (!is_word_and_number(name, shape_word(wb.excel_profile().locale, prst, text_box)) &&
      !is_word_and_number(name, shape_word(ExcelLocale::kEnUS, prst, text_box))) {
    return std::nullopt;
  }
  return default_shape_name(wb, prst, text_box, new_id);
}

}  // namespace formulon
