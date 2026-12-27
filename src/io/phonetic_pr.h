//
// `<phoneticPr>` attribute vocabulary, shared by every path that reads or
// writes a furigana guide.
//
// The element hangs off a string item (`<si>` in the shared-string table,
// `<is>` for an inline string) beside that item's `<rPh>` runs and states
// how Excel renders and generates the ruby: which font, which kana form,
// and how the kana is distributed over the characters it covers.
//
// It is kept here rather than in `phonetic.h` because the model header is
// deliberately free of XML: `PhoneticProperties` holds ordinals, and this
// is the one place that knows their OOXML spelling. The binary container
// needs no counterpart -- XLSB packs the same ordinals into `BrtSSTItem`'s
// trailer numerically.
//
// An absent element and a present-but-bare one resolve differently, which
// is the trap in this part of the format. Excel's ordinals for each
// state, as stored in the `.xlsb` it converts to:
//
//   * No `<phoneticPr>` at all -> `fontId="0"`, `halfwidthKatakana`,
//     `noControl`: the all-zero triple, so a default-constructed
//     `PhoneticProperties` is right and a reader can leave it alone.
//   * `<phoneticPr fontId="0"/>` -> `fullwidthKatakana`, `left`: each
//     attribute falls back to its own schema default, which is a
//     different state from the element being missing.
//
// A stored element keeps the attributes it had: Excel saves a `<phoneticPr
// fontId="1"/>` it read back as written. A guide set in code carries all
// three attributes.

#ifndef FORMULON_IO_PHONETIC_PR_H_
#define FORMULON_IO_PHONETIC_PR_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "io/xml_escape.h"
#include "phonetic.h"

namespace formulon {
namespace io {

/// Maps a `fontId` attribute value to `PhoneticProperties::font_id`: an index
/// past the 16-bit field reads as 0 rather than wrapping onto another font.
inline std::uint16_t parse_phonetic_font_id(std::uint32_t value) {
  return value > 0xFFFFU ? std::uint16_t{0U} : static_cast<std::uint16_t>(value);
}

/// Maps a `type` attribute to `PhoneticProperties::type`.
///
/// A missing or unrecognised attribute is `fullwidthKatakana`, which is
/// *not* the same as the all-zero state a missing element resolves to.
/// Call this only for an element that is actually present.
inline std::uint8_t parse_phonetic_type(std::string_view value) {
  if (value == "halfwidthKatakana") {
    return 0U;
  }
  if (value == "Hiragana") {
    return 2U;
  }
  if (value == "noConversion") {
    return 3U;
  }
  return 1U;  // fullwidthKatakana, the attribute's schema default
}

/// Maps an `alignment` attribute to `PhoneticProperties::alignment`.
/// A missing or unrecognised attribute is `left`, per the same rule.
inline std::uint8_t parse_phonetic_alignment(std::string_view value) {
  if (value == "noControl") {
    return 0U;
  }
  if (value == "center") {
    return 2U;
  }
  if (value == "distributed") {
    return 3U;
  }
  return 1U;  // left, the attribute's schema default
}

inline const char* phonetic_type_name(std::uint8_t type) {
  switch (type) {
    case 1U:
      return "fullwidthKatakana";
    case 2U:
      return "Hiragana";
    case 3U:
      return "noConversion";
    default:
      return "halfwidthKatakana";
  }
}

inline const char* phonetic_alignment_name(std::uint8_t alignment) {
  switch (alignment) {
    case 1U:
      return "left";
    case 2U:
      return "center";
    case 3U:
      return "distributed";
    default:
      return "noControl";
  }
}

/// Appends `<phoneticPr .../>` with the attributes `props` marks present.
inline void append_phonetic_pr(std::string& out, const PhoneticProperties& props) {
  out.append("<phoneticPr");
  if (props.font_id_present != 0U) {
    out.append(" fontId=\"");
    out.append(std::to_string(props.font_id));
    out.push_back('"');
  }
  if (props.type_present != 0U) {
    out.append(" type=\"");
    out.append(phonetic_type_name(props.type));
    out.push_back('"');
  }
  if (props.alignment_present != 0U) {
    out.append(" alignment=\"");
    out.append(phonetic_alignment_name(props.alignment));
    out.push_back('"');
  }
  out.append("/>");
}

/// Appends every `<rPh>` run in order, followed by `<phoneticPr>` when there
/// are runs or `present` marks an element stored without them. The run text
/// is escaped as OOXML element content.
inline void append_phonetic_runs(std::string& out, const std::vector<PhoneticRun>& runs,
                                 const PhoneticProperties& props, bool present) {
  for (const PhoneticRun& run : runs) {
    out.append("<rPh sb=\"");
    out.append(std::to_string(run.sb));
    out.append("\" eb=\"");
    out.append(std::to_string(run.eb));
    out.append("\"><t xml:space=\"preserve\">");
    AppendXmlEscaped(out, run.text);
    out.append("</t></rPh>");
  }
  if (!runs.empty() || present) {
    append_phonetic_pr(out, props);
  }
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_PHONETIC_PR_H_
