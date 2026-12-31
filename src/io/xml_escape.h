//
// Tiny shared helper for OOXML serialisation: escapes the five XML-critical
// characters (`& < > " '`) into named entities. Non-ASCII bytes (UTF-8
// continuation bytes etc.) are emitted verbatim so multi-byte payloads such
// as Japanese sheet names round-trip unchanged.
//
// Lives in its own TU so that both the package-level writer
// (ooxml_writer.cpp) and the cell-level builder (ooxml_writer_cell.cpp) link
// against a single instantiation.

#ifndef FORMULON_IO_XML_ESCAPE_H_
#define FORMULON_IO_XML_ESCAPE_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

namespace formulon {
namespace io {

// Escapes `in` for element text content: `& < > " '` become named
// entities. TAB and LF are legal XML characters that survive element text
// unchanged, so they are written literally. CR would be folded into LF by
// XML line-end normalisation, and every other C0 control is illegal in XML
// 1.0 outright, so both take OOXML's `_xHHHH_` notation; a literal sequence
// that resembles that notation is escaped as `_x005F_xHHHH_` so a
// subsequent OOXML reader preserves it literally.
// See `AppendXmlAttrTextEscaped` for the attribute spelling: lower-case, TAB / LF / CR escaped.
void AppendXmlEscaped(std::string& out, std::string_view in);

// `AppendXmlEscaped` with `'` kept raw, as Excel writes the formula of a
// legacy conditional-format rule or data validation.
void AppendXmlFormulaEscaped(std::string& out, std::string_view in);

// `AppendXmlEscaped`, with every line break (LF or CRLF) written as the raw
// CRLF Excel stores in threaded-comment text and its legacy note. A parser's
// line-end normalisation reads it back as LF.
void AppendXmlEscapedCrlf(std::string& out, std::string_view in);

// True when `in` holds an OOXML `_xHHHH_` escape at `pos`; its unit goes to `*code`.
bool IsOoxmlEscape(std::string_view in, std::size_t pos, std::uint16_t* code);

// Appends the `_xHHHH_` escape of `unit`. Element text spells the digits
// upper-case and attribute text lower-case, as Excel writes each.
void AppendOoxmlEscape(std::string& out, std::uint16_t unit, bool lower = false);

// Encodes OOXML `_xHHHH_` escapes without XML-escaping markup characters.
// Use before assigning text to a DOM node for legacy ST_Xstring payloads:
// pugi::xml will escape `&` / `<` / `>` when it serialises the node.
void AppendOoxmlTextEscaped(std::string& out, std::string_view in);

/// True when `in` is valid UTF-8 with no C0 control (TAB / LF / CR included),
/// U+FFFE or U+FFFF: text an attribute carries verbatim, without references.
bool xml_attribute_text_is_lossless(std::string_view in) noexcept;

// Escapes `in` for a string attribute Excel decodes OOXML `_xHHHH_` notation
// in, read back through `attr_text`. Measured on Mac Excel for sheet @name,
// definedName @name / @comment, table @name / @displayName, tableColumn @name,
// data-validation @promptTitle / @prompt / @errorTitle / @error, pivot
// cacheField and calculatedItem @formula, and threaded-comment persons
// @displayName. `& < "` become named entities and
// `>` `'` stay raw; every C0 control (TAB / LF / CR and NUL included), U+FFFE,
// U+FFFF and a lone surrogate take lower-case `_xhhhh_`, and a
// literal `_xHHHH_` spelling is protected as `_x005f_xHHHH_`, as Excel writes.
// Element text (`AppendXmlEscaped`) spells the notation upper-case and keeps TAB raw.
//
// Every other string attribute is unmeasured and stays on the literal
// `AppendXmlAttrEscaped`: tableColumn @totalsRowLabel, hyperlink attributes,
// pivot captions and names, pivot
// worksheetSource @sheet / @name, slicer-cache @sourceName, cellStyle @name,
// numFmt @formatCode, external-link names and CF @text.
void AppendXmlAttrTextEscaped(std::string& out, std::string_view in);

// Escapes `in` for an attribute value (`name="..."`) read back literally. `& < "` become named
// entities; `>` and `'` stay raw, as Excel writes them. Attribute-value
// normalisation turns a literal TAB / LF / CR into a space, so those three
// are written as the `&#9;` / `&#10;` / `&#13;` character references a
// conforming parser restores verbatim.
//
// No OOXML `_xHHHH_` notation is produced. Readers of these attributes take
// the parser's output directly and never call `AppendOoxmlTextUnescaped`, so an
// escape spelled here would survive into the value on reload and gain
// another six bytes on the next save. Reading an attribute raw is therefore
// the exact inverse of this function: every string an XML 1.0 attribute can
// carry round-trips byte for byte. The bytes it cannot carry -- the C0
// controls other than TAB / LF / CR, and invalid UTF-8 -- are replaced with
// U+FFFD, which makes a second pass a fixed point. U+FFFE / U+FFFF are
// written as is; check `xml_attribute_text_is_lossless` first where that matters.
//
// This is also the escaper for `Relationship/@Target`: an `xsd:anyURI` must
// not gain OOXML escapes, and this function emits none. Element text that is
// read back raw (plain `xsd:string`, e.g. chart `c:f` and `a:t`) uses it too.
void AppendXmlAttrEscaped(std::string& out, std::string_view in);

// Escapes `in` for element text that readers take raw (no OOXML notation):
// control and whitespace handling as `AppendXmlAttrEscaped`, but `>` and `'`
// are written as `&gt;` / `&apos;` as Excel does in element text.
void AppendXmlRawTextEscaped(std::string& out, std::string_view in);

// Appends `in` after decoding OOXML `_xHHHH_` escapes. This is for text
// payloads read from OOXML parts after XML entity decoding; it preserves a
// literal escaped-looking sequence emitted as `_x005F_xHHHH_`.
void AppendOoxmlTextUnescaped(std::string& out, std::string_view in);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XML_ESCAPE_H_
