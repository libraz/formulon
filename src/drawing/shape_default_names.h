#ifndef FORMULON_DRAWING_SHAPE_DEFAULT_NAMES_H_
#define FORMULON_DRAWING_SHAPE_DEFAULT_NAMES_H_

/// @file
/// Default names of shapes added without a name.

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>

namespace formulon {

class Workbook;

/// Whether `name` is `word`, one space and decimal digits; false for a null or empty `word`.
bool is_word_and_number(std::string_view name, const char* word);

/// The name a shape added without one takes: the locale word of a text box or of a preset in Excel's shape
/// gallery and the object id less one, or `Shape <id>` for any other shape.
std::string default_shape_name(const Workbook& wb, std::string_view prst, bool text_box, std::uint32_t id);

/// The default name of the same shape under `new_id` when `name` is its locale word (the workbook's or en_US's)
/// followed by one space and decimal digits; nullopt for any other name, `Shape <n>` included.
std::optional<std::string> renumbered_default_shape_name(const Workbook& wb, std::string_view prst, bool text_box,
                                                         std::string_view name, std::uint32_t new_id);

}  // namespace formulon

#endif  // FORMULON_DRAWING_SHAPE_DEFAULT_NAMES_H_
