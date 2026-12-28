//
// Style-record helpers and font / alignment limits shared by the C-ABI parts that write the font, fill and border
// tables and cell alignment (`styles_mutate.cpp`, `cell_format_patch.cpp`,
// `record_validators.cpp`). Defined in `styles_records.cpp`.

#ifndef FORMULON_C_API_PARTS_STYLES_RECORDS_H_
#define FORMULON_C_API_PARTS_STYLES_RECORDS_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "styles.h"

namespace formulon {
namespace c_api {
namespace parts {

// Alignment bounds of a cell xf record.
// The xlsb cell format stores the indent level in one byte.
// @limit: format
constexpr std::int32_t kMaxIndent = 255;
// Rotation degrees run 0..180 in both file formats; 255 is the vertical-text marker.
// @limit: format
constexpr std::int32_t kMaxTextRotation = 180;
constexpr std::int32_t kVerticalTextRotation = 255;
constexpr std::int32_t kLastReadingOrder = FM_READING_ORDER_RIGHT_TO_LEFT;
// A font charset is one byte in both file formats.
// @limit: format
constexpr std::int32_t kMaxFontCharset = 255;

// Dedup identity of a font / fill / border record: the XML fragment the styles writer emits for it; a fill's
// also carries the gradient numbers the fragment cannot spell (`io::fill_identity`).
std::string font_key(const formulon::FontRecord& value);
std::string fill_key(const formulon::FillRecord& value);
std::string border_key(const formulon::BorderRecord& value);

// Index of the record in `table` whose key equals `candidate`'s, appending `candidate` when none does. The
// candidate's key is built once, so the scan stays linear in the table size.
template <typename Record>
uint32_t find_or_append_record(std::vector<Record>& table, Record candidate, std::string (*key)(const Record&)) {
  const std::string candidate_key = key(candidate);
  for (std::size_t i = 0; i < table.size(); ++i) {
    if (key(table[i]) == candidate_key) {
      return static_cast<uint32_t>(i);
    }
  }
  table.push_back(std::move(candidate));
  return static_cast<uint32_t>(table.size() - 1U);
}

// Copies the attributes `src` states into `out`'s alignment fields; an omitted one takes the schema default.
// `out->has_alignment` is left as it is. `src` has passed `validate`.
void alignment_from_c(const fm_alignment_t& src, formulon::CellXf* out);

// The alignment `xf` states under the writer's `Has*` presence rules; an omitted attribute reads as the default.
fm_alignment_t alignment_to_c(const formulon::CellXf& xf);

// Copies the attributes `src` states into `out`'s protection fields; an omitted one takes the schema default.
// `out->has_protection` is left as it is.
void protection_from_c(const fm_cell_protection_t& src, formulon::CellXf* out);

// The protection `xf` states under the writer's `HasLocked` / `HasHidden` rules; an omitted attribute reads as the
// default.
fm_cell_protection_t protection_to_c(const formulon::CellXf& xf);

// A colour specification from the caller. An out-of-range `kind` degrades to `kNone`; `out_argb` receives the
// record's legacy ARGB field.
formulon::ColorSpec color_from_c(fm_color_t src, std::uint32_t* out_argb);

// The engine fill of a validated `fm_fill_t`; a gradient fill carries no pattern fields.
formulon::FillRecord fill_from_c(const fm_fill_t& record);

// Seeds the reserved index-0 font, fill and border (and cell xf) of a table a package without `xl/styles.xml` left
// empty.
void ensure_default_style_roots(formulon::StylesTable& styles);
void ensure_default_cell_xf(formulon::StylesTable& styles);

// A stated font size is `1..409` points: 0 when `size_pt` is in range, else `FM_STATUS_INVALID_ARGUMENT`.
// `path` is the C path of the font that carries it.
fm_status_t check_font_size_pt(double size_pt, const std::string& path);

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

#endif  // FORMULON_C_API_PARTS_STYLES_RECORDS_H_
