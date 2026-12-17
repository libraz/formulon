
#include "io/xml_escape.h"

#include <cstdint>
#include <string>
#include <string_view>

#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace io {
namespace {

bool IsOoxmlEscape(std::string_view in, std::size_t pos, std::uint16_t* code) {
  if (pos + 7U > in.size() || in[pos] != '_' || in[pos + 1U] != 'x' || in[pos + 6U] != '_') {
    return false;
  }
  std::uint16_t value = 0;
  for (std::size_t i = pos + 2U; i < pos + 6U; ++i) {
    const char c = in[i];
    const int digit = strings::hex_digit_value(c);
    if (digit < 0) {
      return false;
    }
    value = static_cast<std::uint16_t>((value << 4U) | static_cast<std::uint16_t>(digit));
  }
  *code = value;
  return true;
}

// Element text spells the digits upper-case and attribute text lower-case, as Excel writes each.
void AppendOoxmlEscape(std::string& out, std::uint16_t unit, bool lower = false) {
  out.append("_x");
  for (int shift = 12; shift >= 0; shift -= 4) {
    const char digit = strings::hex_digit_upper(static_cast<unsigned>(unit >> shift));
    out.push_back(lower ? strings::ascii_to_lower(digit) : digit);
  }
  out.push_back('_');
}

// The surrogate a 3-byte ED A0..BF form at `in[i]` carries, or 0 for any other bytes.
std::uint32_t LoneSurrogateAt(std::string_view in, std::size_t i) {
  if (static_cast<unsigned char>(in[i]) != 0xEDU) {
    return 0U;
  }
  std::size_t step = 0;
  const std::uint32_t cp = decode_utf8_step(in, i, &step);
  return step == 3U && cp >= 0xD800U && cp <= 0xDFFFU ? cp : 0U;
}

enum class XmlEscapingMode { kElementText, kFormulaText, kAttribute, kAttributeText, kRawText, kOoxmlNotationOnly };

void AppendXmlEscapedImpl(std::string& out, std::string_view in, XmlEscapingMode mode) {
  // Literal attribute values and raw text carry no notation; raw text spells `>` and `'` as entities.
  const bool literal = mode == XmlEscapingMode::kAttribute || mode == XmlEscapingMode::kRawText;
  // Attribute text carries the notation in lower-case hex, for TAB / LF / CR and U+FFFE / U+FFFF too.
  const bool attribute_text = mode == XmlEscapingMode::kAttributeText;
  for (std::size_t i = 0; i < in.size(); ++i) {
    const char raw = in[i];
    const unsigned char byte = static_cast<unsigned char>(raw);
    if (byte >= 0x80U) {
      const Utf8DecodeResult decoded = decode_first_utf8_codepoint(in.substr(i));
      const std::uint32_t surrogate = decoded.valid || literal ? 0U : LoneSurrogateAt(in, i);
      if (surrogate != 0U) {
        // A lone surrogate is spelt `_xHHHH_`, as Excel does; a high one
        // followed by a low one is the character they pair into.
        const std::uint32_t low = surrogate <= 0xDBFFU && i + 3U < in.size() ? LoneSurrogateAt(in, i + 3U) : 0U;
        if (low >= 0xDC00U) {
          append_utf8_scalar(out, 0x10000U + ((surrogate - 0xD800U) << 10U) + (low - 0xDC00U));
          i += 5U;
        } else {
          AppendOoxmlEscape(out, static_cast<std::uint16_t>(surrogate), attribute_text);
          i += 2U;
        }
      } else if (!decoded.valid) {
        // The XML declaration promises UTF-8. Replace an invalid source byte
        // rather than serialising a malformed OOXML part that no conforming
        // XML reader can reopen.
        out.append("\xEF\xBF\xBD");
      } else if (attribute_text && (decoded.codepoint == 0xFFFEU || decoded.codepoint == 0xFFFFU)) {
        AppendOoxmlEscape(out, static_cast<std::uint16_t>(decoded.codepoint), /*lower=*/true);
        i += decoded.byte_len - 1U;
      } else {
        out.append(in.data() + i, decoded.byte_len);
        i += decoded.byte_len - 1U;
      }
      continue;
    }
    if (!literal) {
      // Element text, attribute text and notation-only DOM text are decoded
      // by `AppendOoxmlTextUnescaped` on the way back in, so they may carry
      // the notation and must protect a literal `_xHHHH_` spelling behind
      // `_x005F_`. Literal attribute values are read straight off the parser,
      // so emitting either form there would leave the escape text itself in
      // the value and grow it by six bytes on every save.
      std::uint16_t ignored = 0;
      if (IsOoxmlEscape(in, i, &ignored)) {
        out.append(attribute_text ? "_x005f_" : "_x005F_");
        continue;
      }
    }
    // TAB / LF / CR are legal XML 1.0 characters, so element text writes them
    // through the `switch` below; attribute text escapes them as Excel does.
    // Every other C0 control is XML-illegal: the notation spells it, while a
    // literal attribute value -- having no reader that would decode one --
    // replaces it, exactly as an invalid UTF-8 byte is replaced above.
    const bool xml_legal_control = raw == '\t' || raw == '\n' || raw == '\r';
    if (byte < 0x20U && (!xml_legal_control || attribute_text)) {
      if (literal) {
        out.append("\xEF\xBF\xBD");
      } else {
        AppendOoxmlEscape(out, byte, attribute_text);
      }
      continue;
    }
    if (mode == XmlEscapingMode::kOoxmlNotationOnly && raw != '\r') {
      out.push_back(raw);
      continue;
    }
    switch (raw) {
      case '&':
        out.append("&amp;");
        break;
      case '<':
        out.append("&lt;");
        break;
      case '>':
        // Excel writes `>` and `'` raw inside attribute values.
        if (mode == XmlEscapingMode::kAttribute || attribute_text) {
          out.push_back(raw);
        } else {
          out.append("&gt;");
        }
        break;
      case '"':
        out.append("&quot;");
        break;
      case '\'':
        if (mode == XmlEscapingMode::kAttribute || attribute_text || mode == XmlEscapingMode::kFormulaText) {
          out.push_back(raw);
        } else {
          out.append("&apos;");
        }
        break;
      case '\t':
        if (literal) {
          out.append("&#9;");
        } else {
          out.push_back(raw);
        }
        break;
      case '\n':
        if (literal) {
          out.append("&#10;");
        } else {
          out.push_back(raw);
        }
        break;
      case '\r':
        // A raw CR is folded into LF by XML line-end normalisation in both
        // contexts, so it can never be written literally. Attributes take a
        // character reference like the other two whitespace controls;
        // element text takes the OOXML escape, matching what Excel writes
        // for a CR inside a `<t>` payload.
        if (literal) {
          out.append("&#13;");
        } else {
          AppendOoxmlEscape(out, byte);
        }
        break;
      default:
        out.push_back(raw);
        break;
    }
  }
}

}  // namespace

bool xml_attribute_text_is_lossless(std::string_view in) noexcept {
  while (!in.empty()) {
    const Utf8DecodeResult decoded = decode_first_utf8_codepoint(in);
    if (!decoded.valid || decoded.codepoint < 0x20U || decoded.codepoint == 0xFFFEU || decoded.codepoint == 0xFFFFU) {
      return false;
    }
    in.remove_prefix(decoded.byte_len);
  }
  return true;
}

void AppendXmlEscaped(std::string& out, std::string_view in) {
  AppendXmlEscapedImpl(out, in, XmlEscapingMode::kElementText);
}

void AppendXmlFormulaEscaped(std::string& out, std::string_view in) {
  AppendXmlEscapedImpl(out, in, XmlEscapingMode::kFormulaText);
}

void AppendXmlEscapedCrlf(std::string& out, std::string_view in) {
  std::size_t start = 0;
  for (std::size_t lf = in.find('\n'); lf != std::string_view::npos; lf = in.find('\n', start)) {
    const std::size_t end = lf > start && in[lf - 1U] == '\r' ? lf - 1U : lf;
    AppendXmlEscapedImpl(out, in.substr(start, end - start), XmlEscapingMode::kElementText);
    out.append("\r\n");
    start = lf + 1U;
  }
  AppendXmlEscapedImpl(out, in.substr(start), XmlEscapingMode::kElementText);
}

void AppendOoxmlTextEscaped(std::string& out, std::string_view in) {
  AppendXmlEscapedImpl(out, in, XmlEscapingMode::kOoxmlNotationOnly);
}

void AppendXmlAttrEscaped(std::string& out, std::string_view in) {
  AppendXmlEscapedImpl(out, in, XmlEscapingMode::kAttribute);
}

void AppendXmlAttrTextEscaped(std::string& out, std::string_view in) {
  AppendXmlEscapedImpl(out, in, XmlEscapingMode::kAttributeText);
}

void AppendXmlRawTextEscaped(std::string& out, std::string_view in) {
  AppendXmlEscapedImpl(out, in, XmlEscapingMode::kRawText);
}

void AppendOoxmlTextUnescaped(std::string& out, std::string_view in) {
  for (std::size_t i = 0; i < in.size();) {
    std::uint16_t code = 0;
    if (!IsOoxmlEscape(in, i, &code)) {
      out.push_back(in[i++]);
      continue;
    }
    i += 7U;
    if (code >= 0xD800U && code <= 0xDBFFU) {
      std::uint16_t low = 0;
      if (IsOoxmlEscape(in, i, &low) && low >= 0xDC00U && low <= 0xDFFFU) {
        i += 7U;
        out.append(encode_utf8_scalar(0x10000U + ((static_cast<std::uint32_t>(code) - 0xD800U) << 10U) +
                                      (static_cast<std::uint32_t>(low) - 0xDC00U)));
        continue;
      }
    }
    // An unpaired surrogate is kept in its 3-byte form, as Excel keeps it in cell text.
    append_utf8_codepoint(out, code);
  }
}

}  // namespace io
}  // namespace formulon
