//
// SAX-style scanner for `xl/worksheets/sheet*.xml`. See the header for
// the public contract.
//
// Implementation strategy:
//   * Single forward pass over the byte buffer, never random-access.
//   * Scratch buffers are reused across rows/cells: the scanner only
//     allocates when a text node needs entity decoding / XML normalization
//     (`&amp;`, CRLF, etc.) or
//     OOXML escape decoding (`_xHHHH_`) for formula text and legacy `t="str"`
//     cached values, or
//     when the inline-string body contains nested `<r>` runs whose
//     concatenation cannot be expressed as a single byte slice. Plain
//     `<v>123</v>` and `<t>hello</t>` payloads are returned as
//     zero-copy `string_view`s into the input.
//   * The element vocabulary recognised by the parser is intentionally
//     narrow (sheetData, row, c, f, v, is, t, r). Everything else is
//     skipped via a depth-counted scan that walks past nested elements
//     in O(content) time.

#include "io/sax_xml_reader.h"

// On WASM the OOXML reader's `kSaxThresholdBytes` is `SIZE_MAX`, so
// `read_sheet_data_sax` is statically unreachable and the linker
// drops both it and `scan_sheet_data`. `#if`-guarding the entire TU
// off in that build configuration removes the *compile-time* cost of
// the streaming scanner as well, keeping `formulon_core` lean.
//
// Native builds and any WASM build that opts in via
// `-DFORMULON_WASM_ENABLE_SAX=1` keep the implementation. Tests live
// on the native build path so they always see the full
// implementation.
#if !defined(FORMULON_WASM) || defined(FORMULON_WASM_ENABLE_SAX)

#include <cstdint>
#include <cstring>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/ooxml_defs.h"
#include "io/phonetic_pr.h"
#include "io/styles_reader.h"
#include "io/text_runs.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "io/xsd_int.h"
#include "io/zip_reader.h"
#include "phonetic.h"
#include "pugixml.hpp"
#include "text_run.h"
#include "utils/a1_ref.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace io {
namespace {

/// Skips ASCII whitespace at `*p`, advancing the pointer.
void SkipSpace(const char* end, const char** p) noexcept {
  while (*p < end && is_xml_space(**p)) {
    ++(*p);
  }
}

/// Builds a `kIoXmlParse` error. We intentionally drop the per-call-
/// site message and offset hint: keeping a single static error keeps
/// the linker from emitting per-callsite rodata strings + `to_string`
/// instantiations, which together cost noticeable WASM bytes. The
/// scanner is malformed-input-resistant; callers get a structured
/// error code (`kIoXmlParse`) and a generic message.
Error MakeXmlParseError(std::size_t /*offset*/, const char* /*what*/) {
  return make_error(FormulonErrorCode::kIoXmlParse, "malformed sheet xml", "context=sax_xml_reader");
}

// ---------------------------------------------------------------------------
// Tag scanner.
// ---------------------------------------------------------------------------

/// Outcome of scanning one element header (between `<` and the matching
/// `>` or `/>`).
struct NamespaceScope;

struct TagHeader {
  std::string_view name;               // the name matched against SpreadsheetML (see `EnterScope`)
  std::string_view qname;              // the name as written
  std::string_view raw_attrs;          // raw bytes of the attribute region (post-name, pre-`>`/`/>`)
  bool self_closing = false;           // true if the tag ended with `/>`
  bool is_end_tag = false;             // true if this was a `</name>` close tag
  std::size_t lt_offset = 0;           // byte offset of the opening `<`
  std::size_t end_offset = 0;          // byte offset just past the closing `>` / `/>`
  const NamespaceScope* ns = nullptr;  // the bindings in force, for a part that respells a namespace
  std::size_t scope_end = 0;           // bindings `ns` holds for this element and its children
};

/// Namespace bindings in force while the scanner walks a part that
/// `declares_respelled_namespace` flags; a part in Excel's own spelling has
/// none and never builds one. Each binding records whether its prefix reads
/// as SpreadsheetML, decided by `find_canonical_prefix` -- the table the DOM
/// respelling uses -- so both paths read every name alike.
struct NamespaceScope {
  struct Binding {
    std::string_view prefix;  // empty for the default namespace
    bool spreadsheet_ml = false;
  };
  std::vector<Binding> bindings;
  std::string decoded_uri;
};

/// Whether a name under `prefix` reads as SpreadsheetML with `scope`'s first
/// `end` bindings in force. An undeclared default does, as the DOM path keeps
/// such a name as written; an undeclared prefix does not.
bool ReadsAsSpreadsheetMl(const NamespaceScope& scope, std::size_t end, std::string_view prefix) {
  for (std::size_t i = end; i-- > 0U;) {
    if (scope.bindings[i].prefix == prefix) {
      return scope.bindings[i].spreadsheet_ml;
    }
  }
  return prefix.empty();
}

/// `qname` without its prefix when that prefix reads as SpreadsheetML in
/// `header`'s scope; otherwise a name no SpreadsheetML element carries.
std::string_view SpreadsheetMlName(const TagHeader& header, std::string_view qname) {
  const std::size_t colon = qname.find(':');
  const std::string_view prefix = colon == std::string_view::npos ? std::string_view{} : qname.substr(0, colon);
  if (!ReadsAsSpreadsheetMl(*header.ns, header.scope_end, prefix)) {
    return ":";
  }
  return colon == std::string_view::npos ? qname : qname.substr(colon + 1U);
}

/// Advances `*p` just past the first `len`-byte `terminator` at or after `*p`.
/// Returns false, with `*p` near `end`, when none remains.
inline bool ScanPast(const char** p, const char* end, const char* terminator, std::size_t len) {
  while (*p + (len - 1U) < end) {
    if (**p == terminator[0] && std::memcmp(*p, terminator, len) == 0) {
      *p += len;
      return true;
    }
    ++(*p);
  }
  return false;
}

/// Skips the rest of an XML processing instruction (`<? ... ?>`),
/// comment (`<!-- ... -->`), or CDATA (`<![CDATA[ ... ]]>`). On entry
/// `*p` points just past the leading `<`. Returns true on success.
bool SkipMarkupNonElement(const char* end, const char** p, std::size_t base_offset, Error* err) {
  if (*p >= end) {
    *err = MakeXmlParseError(base_offset, "unterminated markup at '<'");
    return false;
  }
  const char first = **p;
  if (first == '?') {
    // Processing instruction: scan to "?>".
    ++(*p);
    if (ScanPast(p, end, "?>", 2U)) {
      return true;
    }
    *err = MakeXmlParseError(base_offset, "unterminated <? processing instruction");
    return false;
  }
  if (first == '!') {
    // Comment "<!--" or CDATA "<![CDATA[" or DOCTYPE.
    ++(*p);
    if (*p + 1 < end && (*p)[0] == '-' && (*p)[1] == '-') {
      *p += 2;  // past "--"
      if (ScanPast(p, end, "-->", 3U)) {
        return true;
      }
      *err = MakeXmlParseError(base_offset, "unterminated <!-- comment");
      return false;
    }
    if (*p + 7 < end && std::memcmp(*p, "[CDATA[", 7) == 0) {
      *p += 7;
      if (ScanPast(p, end, "]]>", 3U)) {
        return true;
      }
      *err = MakeXmlParseError(base_offset, "unterminated <![CDATA[ section");
      return false;
    }
    // Generic <!...>: scan to matching '>'.
    while (*p < end) {
      if (**p == '>') {
        ++(*p);
        return true;
      }
      ++(*p);
    }
    *err = MakeXmlParseError(base_offset, "unterminated <! markup");
    return false;
  }
  return false;  // not a non-element markup; caller handles as a tag.
}

/// Reads one element header starting at `*p` (which must point just
/// past `<`). On success advances `*p` to byte after `>` / `/>` and
/// fills `out`. Returns false on malformed input (`*err` set).
bool ParseTagHeader(const char* begin, const char* end, const char** p, TagHeader* out, Error* err) {
  const std::size_t base = static_cast<std::size_t>(*p - begin);
  if (*p >= end) {
    *err = MakeXmlParseError(base, "unexpected end of input inside tag");
    return false;
  }
  out->is_end_tag = (**p == '/');
  if (out->is_end_tag) {
    ++(*p);
  }
  // Element name = chars while not whitespace, '/', '>'.
  const char* name_begin = *p;
  while (*p < end) {
    const char c = **p;
    if (is_xml_space(c) || c == '/' || c == '>') {
      break;
    }
    ++(*p);
  }
  if (*p == name_begin) {
    *err = MakeXmlParseError(base, "empty element name");
    return false;
  }
  out->lt_offset = base - 1U;
  out->name = std::string_view(name_begin, static_cast<std::size_t>(*p - name_begin));
  out->qname = out->name;

  // Attribute span (or whitespace-then-close) up to the closing > / />.
  // XML forbids only `<` and `&` inside an attribute value, so a literal
  // `>` or `/` there is ordinary text and must not end the tag. Track the
  // active quote character -- either delimiter is legal -- and recognise a
  // delimiter only outside one.
  const char* attrs_begin = *p;
  char quote = '\0';
  while (*p < end) {
    const char c = **p;
    if (quote != '\0') {
      if (c == quote) {
        quote = '\0';
      }
      ++(*p);
      continue;
    }
    if (c == '"' || c == '\'') {
      quote = c;
      ++(*p);
      continue;
    }
    if (c == '>') {
      out->raw_attrs = std::string_view(attrs_begin, static_cast<std::size_t>(*p - attrs_begin));
      out->self_closing = false;
      ++(*p);
      out->end_offset = static_cast<std::size_t>(*p - begin);
      return true;
    }
    if (c == '/' && *p + 1 < end && (*p)[1] == '>') {
      out->raw_attrs = std::string_view(attrs_begin, static_cast<std::size_t>(*p - attrs_begin));
      out->self_closing = true;
      *p += 2;
      out->end_offset = static_cast<std::size_t>(*p - begin);
      return true;
    }
    ++(*p);
  }
  *err = MakeXmlParseError(base,
                           quote != '\0' ? "unterminated attribute value" : "unterminated tag (no closing '>' / '/>')");
  return false;
}

/// Which kind of node the returned text run came from. A CDATA run is
/// normalized for end-of-line but never entity-decoded.
enum class TextRunKind : std::uint8_t { kPcdata, kCdata };

/// Decodes a character-data run into `out`. A PCDATA run has its
/// entities decoded and pugixml's `parse_default` end-of-line conversion
/// applied (literal CR and CRLF become one LF); character references are
/// decoded after that distinction, so `&#13;` stays a character-reference
/// newline rather than literal XML whitespace. A CDATA run takes the
/// end-of-line conversion only.
void DecodeTextRunInto(std::string_view src, TextRunKind kind, std::string* out);

/// Decodes entities and applies pugixml's `parse_wconv_attribute` conversion:
/// literal TAB/LF/CR become spaces, with CRLF counted as one space. Character
/// references are not whitespace-normalized.
void DecodeAttributeInto(std::string_view src, std::string* out);

/// Reads attribute "key=\"value\"" pairs out of `raw_attrs`. Quotes may
/// be `"` or `'`. Stops on first malformed input and returns the
/// captured pair count so far (callers tolerate partial sets — the
/// vocabulary we care about is small and well-formed in practice).
struct AttrIterator {
  std::string_view rest;

  void skip_space() noexcept {
    while (!rest.empty() && is_xml_space(rest.front())) {
      rest.remove_prefix(1);
    }
  }

  /// Pulls the next attribute. Returns false when no more remain.
  bool next(std::string_view* key, std::string_view* value) noexcept {
    skip_space();
    if (rest.empty()) {
      return false;
    }
    // Key = chars up to '=' (no whitespace permitted in well-formed XML
    // but be lenient).
    std::size_t i = 0;
    while (i < rest.size() && rest[i] != '=' && !is_xml_space(rest[i])) {
      ++i;
    }
    if (i == 0 || i == rest.size()) {
      return false;
    }
    *key = rest.substr(0, i);
    rest.remove_prefix(i);
    skip_space();
    if (rest.empty() || rest.front() != '=') {
      return false;
    }
    rest.remove_prefix(1);  // '='
    skip_space();
    if (rest.empty()) {
      return false;
    }
    const char quote = rest.front();
    if (quote != '"' && quote != '\'') {
      return false;
    }
    rest.remove_prefix(1);
    std::size_t j = 0;
    while (j < rest.size() && rest[j] != quote) {
      ++j;
    }
    if (j == rest.size()) {
      return false;
    }
    *value = rest.substr(0, j);
    rest.remove_prefix(j + 1);  // past closing quote
    return true;
  }
};

/// Looks up `name` among the attributes of `header` and returns its raw
/// value, or an empty `string_view` when absent. The returned view aliases
/// into the input buffer and may carry XML entity references such as
/// `&amp;` or `&#xNN;` verbatim — callers that need canonical text must
/// route the result through `AttrOfDecoded` instead.
/// Whether attribute `key` of `header` is `name`: as written or, in a part
/// that respells a namespace, under a prefix that reads as SpreadsheetML.
/// An unprefixed attribute is in no namespace and is always read as written.
bool AttrNameIs(const TagHeader& header, std::string_view key, std::string_view name) noexcept {
  if (key == name) {
    return true;
  }
  if (header.ns == nullptr || key.size() <= name.size() + 1U) {
    return false;
  }
  const std::size_t colon = key.size() - name.size() - 1U;
  return key[colon] == ':' && key.substr(colon + 1U) == name && key.find(':') == colon &&
         ReadsAsSpreadsheetMl(*header.ns, header.scope_end, key.substr(0, colon));
}

std::string_view AttrOfRaw(const TagHeader& header, std::string_view name) noexcept {
  AttrIterator it{header.raw_attrs};
  std::string_view k;
  std::string_view v;
  while (it.next(&k, &v)) {
    if (AttrNameIs(header, k, name)) {
      return v;
    }
  }
  return {};
}

/// Whether `header` carries attribute `name`, whatever its value.
bool HasAttr(const TagHeader& header, std::string_view name) noexcept {
  AttrIterator it{header.raw_attrs};
  std::string_view k;
  std::string_view v;
  while (it.next(&k, &v)) {
    if (AttrNameIs(header, k, name)) {
      return true;
    }
  }
  return false;
}

/// Same as `AttrOfRaw` but transparently decodes XML entity references
/// (`&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;`, `&#N;`, `&#xN;`) and applies
/// literal attribute-whitespace normalization into canonical UTF-8 text.
/// When decoding or normalization is required the result is materialised
/// into `*scratch` and the returned view aliases that buffer; the caller must
/// keep `*scratch` alive for the lifetime of the returned view. When neither
/// operation is needed, the function returns a zero-copy view into the input
/// buffer and does not touch `*scratch`.
///
/// Excel-emitted worksheet output rarely needs decoding here — `r="A1"`,
/// `t="n"` and friends are pure ASCII — but third-party producers and
/// hand-rolled fixtures do exercise the entity path (e.g. `r="A&amp;amp;
/// B1"`-shaped pathological cases that, while ill-typed, are still
/// well-formed XML). Skipping decoding produces a `kIoSheetCorrupt` parse
/// failure that masquerades as a bad reference; decoding here keeps the
/// SAX path symmetric with the text-node path (`<v>` / `<t>`) which has
/// always run through the same XML conversion helpers as text nodes.
std::string_view DecodeAttr(std::string_view raw, std::string* scratch) {
  // An entity reference or a literal TAB/LF/CR is the only reason to decode.
  if (raw.find_first_of("&\t\n\r") == std::string_view::npos) {
    return raw;
  }
  DecodeAttributeInto(raw, scratch);
  return std::string_view(*scratch);
}

std::string_view AttrOfDecoded(const TagHeader& header, std::string_view name, std::string* scratch) {
  return DecodeAttr(AttrOfRaw(header, name), scratch);
}

/// Puts `*header` in the scope of its parent, whose bindings end at
/// `parent_end`: drops what an earlier sibling declared, pushes the
/// element's own declarations and reads its name by namespace. A part in
/// Excel's own spelling passes a null `scope` and keeps every name as written.
void EnterScope(NamespaceScope* scope, std::size_t parent_end, TagHeader* header) {
  if (scope == nullptr) {
    return;
  }
  scope->bindings.resize(parent_end);
  if (!header->is_end_tag) {
    constexpr std::string_view kXmlns = "xmlns";
    AttrIterator it{header->raw_attrs};
    std::string_view key;
    std::string_view value;
    while (it.next(&key, &value)) {
      if (key.substr(0, kXmlns.size()) != kXmlns || (key.size() > kXmlns.size() && key[kXmlns.size()] != ':')) {
        continue;
      }
      const std::string_view prefix = key.size() > kXmlns.size() ? key.substr(kXmlns.size() + 1U) : std::string_view{};
      const std::string_view uri = DecodeAttr(value, &scope->decoded_uri);
      std::string_view canonical;
      // `xmlns=""` returns unprefixed names to no namespace, which the DOM path reads as written.
      const bool spreadsheet_ml =
          uri.empty() ? prefix.empty() : find_canonical_prefix(uri, kNsSpreadsheetMl, &canonical) && canonical.empty();
      scope->bindings.push_back({prefix, spreadsheet_ml});
    }
  }
  header->ns = scope;
  header->scope_end = scope->bindings.size();
  header->name = SpreadsheetMlName(*header, header->qname);
}

/// `AttrOfRaw` for the `N` distinct `names` in one walk of the attributes; the
/// first occurrence of a name wins and an absent one leaves `out[i]` empty.
template <std::size_t N>
void AttrsOfRaw(const TagHeader& header, const std::string_view (&names)[N], std::string_view (&out)[N]) noexcept {
  bool seen[N] = {};
  constexpr std::size_t count = N;
  for (std::size_t i = 0; i < count; ++i) {
    out[i] = std::string_view{};
  }
  AttrIterator it{header.raw_attrs};
  std::string_view k;
  std::string_view v;
  while (it.next(&k, &v)) {
    for (std::size_t i = 0; i < count; ++i) {
      if (!seen[i] && AttrNameIs(header, k, names[i])) {
        out[i] = v;
        seen[i] = true;
        break;
      }
    }
  }
}

/// Reads a non-negative integer from a decoded attribute, returning
/// `fallback` when it is absent or does not use the SAX path's strict XSD
/// lexical form.
std::uint32_t AttrUintOrDecoded(const TagHeader& header, std::string_view name, std::uint32_t fallback,
                                std::string* scratch) {
  std::uint32_t out = 0;
  return parse_xsd_nonneg_int(AttrOfDecoded(header, name, scratch), &out) ? out : fallback;
}

// ---------------------------------------------------------------------------
// Text decoding.
// ---------------------------------------------------------------------------

/// Defined below; `ScanTextContent` uses it to discard a child element
/// that follows the character-data run it returns.
bool SkipUntilClose(const char* begin, const char* end, const char** p, Error* err);

/// Extracts the text content of an element whose opening tag has just
/// been parsed (`*p` points at the first byte after `>`). Returns the raw
/// byte slice of the element's first character-data node (possibly with
/// entities), reports through `kind` whether that node was PCDATA or a
/// CDATA section, advances `*p` to the byte after `</name>`, and sets
/// `needs_processing` when the slice needs entity decoding or
/// pugixml-compatible end-of-line normalization.
///
/// Caller decides whether to decode / normalize the text (cheap path: if
/// `needs_processing` is false, the slice can be returned verbatim as a
/// `string_view` into the input).
bool ScanTextContent(const char* begin, const char* end, const char** p, std::string_view tag_name,
                     std::string_view* raw_content, bool* needs_processing, TextRunKind* kind, Error* err) {
  *raw_content = std::string_view();
  *needs_processing = false;
  *kind = TextRunKind::kPcdata;
  // The DOM path reads an element's text as the value of its first
  // PCDATA-or-CDATA child, so a CDATA section, a comment, a processing
  // instruction or a child element all end the character-data run before
  // them and everything past the first run is discarded. Comments and
  // processing instructions form no node under `parse_default`; CDATA and
  // elements do, which is what decides the fate of a whitespace-only run
  // below.
  bool captured = false;
  bool any_node = false;
  const char* run_begin = *p;
  // Classified while scanning rather than by re-walking the run: this is
  // the streaming reader's hot loop, and it exists for sheets large enough
  // that a second pass over every text payload would show.
  bool run_has_non_space = false;
  bool run_has_special = false;
  while (*p < end) {
    const char c = **p;
    if (c != '<') {
      run_has_non_space = run_has_non_space || !is_xml_space(c);
      run_has_special = run_has_special || c == '&' || c == '\r';
      ++(*p);
      continue;
    }
    const std::string_view run(run_begin, static_cast<std::size_t>(*p - run_begin));
    const std::size_t lt_off = static_cast<std::size_t>(*p - begin);
    ++(*p);  // past '<'
    const bool at_close = (*p < end && **p == '/');
    // `parse_ws_pcdata_single` keeps a whitespace-only run only when it
    // ends up being the element's sole child, so it survives exactly when
    // the parent's close tag terminates it and nothing has been emitted
    // before it.
    const bool run_is_node = !run.empty() && (run_has_non_space || (at_close && !any_node));
    if (run_is_node) {
      if (!captured) {
        *raw_content = run;
        *needs_processing = run_has_special;
        captured = true;
      }
      any_node = true;
    }

    if (at_close) {
      ++(*p);  // past '/'
      const char* close_name_begin = *p;
      while (*p < end && **p != '>' && !is_xml_space(**p)) {
        ++(*p);
      }
      const std::string_view close_name(close_name_begin, static_cast<std::size_t>(*p - close_name_begin));
      if (close_name != tag_name) {
        *err = MakeXmlParseError(static_cast<std::size_t>(close_name_begin - begin), "unexpected close tag");
        return false;
      }
      SkipSpace(end, p);
      if (*p >= end || **p != '>') {
        *err = MakeXmlParseError(static_cast<std::size_t>(*p - begin), "unterminated close tag");
        return false;
      }
      ++(*p);  // past '>'
      return true;
    }

    if (*p < end && (**p == '!' || **p == '?')) {
      // Classify before skipping: the same bound `SkipMarkupNonElement`
      // uses, so the two agree on what a CDATA section is.
      const char* markup = *p;
      const bool is_cdata = (end - markup) > 8 && std::memcmp(markup, "![CDATA[", 8) == 0;
      if (!SkipMarkupNonElement(end, p, lt_off, err)) {
        return false;
      }
      if (is_cdata) {
        const char* body_begin = markup + 8;
        const char* body_end = *p - 3;  // before the closing "]]>"
        if (!captured && body_end >= body_begin) {
          *raw_content = std::string_view(body_begin, static_cast<std::size_t>(body_end - body_begin));
          *needs_processing = raw_content->find('\r') != std::string_view::npos;
          *kind = TextRunKind::kCdata;
          captured = true;
        }
        any_node = true;
      }
      run_begin = *p;
      run_has_non_space = false;
      run_has_special = false;
      continue;
    }

    // A child element contributes no character data of its own, but it is
    // a node, so it ends the preceding run and is skipped whole.
    TagHeader child;
    if (!ParseTagHeader(begin, end, p, &child, err)) {
      return false;
    }
    if (child.is_end_tag) {
      *err = MakeXmlParseError(lt_off, "unexpected close tag");
      return false;
    }
    if (!child.self_closing && !SkipUntilClose(begin, end, p, err)) {
      return false;
    }
    any_node = true;
    run_begin = *p;
    run_has_non_space = false;
    run_has_special = false;
  }
  *err = MakeXmlParseError(static_cast<std::size_t>(run_begin - begin), "unterminated text content");
  return false;
}

/// `ScanTextContent` plus XML entity and line-ending normalization: `*text` is
/// the element's character data, a view into the source when it needs no
/// processing and into `*decoded` otherwise. OOXML `_xHHHH_` decoding is
/// semantic-slot-specific and happens after this function where needed.
bool ReadElementText(const char* begin, const char* end, const char** p, std::string_view tag_qname,
                     std::string* decoded, std::string_view* text, Error* err) {
  bool needs_processing = false;
  TextRunKind kind = TextRunKind::kPcdata;
  if (!ScanTextContent(begin, end, p, tag_qname, text, &needs_processing, &kind, err)) {
    return false;
  }
  if (needs_processing) {
    DecodeTextRunInto(*text, kind, decoded);
    *text = std::string_view(*decoded);
  }
  return true;
}

/// Decodes OOXML escapes without invalidating `text` when it currently views
/// the XML-decoded scratch buffer. The scratch buffer is needed only for slots
/// whose text actually contains an escape introducer.
void DecodeOoxmlTextIfPresent(std::string_view* text, std::string* decoded) {
  if (text->find("_x") == std::string_view::npos) {
    return;
  }
  decoded->clear();
  AppendOoxmlTextUnescaped(*decoded, *text);
  *text = std::string_view(*decoded);
}

/// Decodes the five predefined XML entity references (`&amp; &lt; &gt;
/// &quot; &apos;`) plus decimal (`&#N;`) and hex (`&#xN;`) numeric
/// character references into `out`. Unknown / malformed `&...;` forms
/// are emitted verbatim — Excel does not exercise this path in
/// well-formed output, but third-party producers occasionally emit
/// numeric refs, and some hand-rolled fixtures use entity-encoded
/// attribute values that the attribute iterator now plumbs through this
/// helper.
/// `kCdata` shares PCDATA's end-of-line conversion but performs no
/// entity decoding: inside a CDATA section `&amp;` is five characters,
/// not one.
enum class XmlNormalization : std::uint8_t { kPcdata, kAttribute, kCdata };

void DecodeXmlInto(std::string_view src, std::string* out, XmlNormalization normalization) {
  out->clear();
  out->reserve(src.size());
  for (std::size_t i = 0; i < src.size();) {
    const char c = src[i];
    if ((normalization == XmlNormalization::kPcdata || normalization == XmlNormalization::kCdata) && c == '\r') {
      out->push_back('\n');
      ++i;
      if (i < src.size() && src[i] == '\n') {
        ++i;
      }
      continue;
    }
    if (normalization == XmlNormalization::kAttribute) {
      if (c == '\r') {
        out->push_back(' ');
        ++i;
        if (i < src.size() && src[i] == '\n') {
          ++i;
        }
        continue;
      }
      if (c == '\t' || c == '\n') {
        out->push_back(' ');
        ++i;
        continue;
      }
    }
    if (c != '&' || normalization == XmlNormalization::kCdata) {
      out->push_back(c);
      ++i;
      continue;
    }
    std::size_t semi = std::string_view::npos;
    for (std::size_t j = i + 1; j < src.size(); ++j) {
      // A second ampersand before a semicolon means this ampersand is not
      // the start of a reference. Leave it raw and let the next iteration
      // inspect the later candidate independently, matching pugixml's
      // permissive malformed-reference handling without an arbitrary length
      // cap on legal references with leading zeroes.
      if (src[j] == '&') {
        break;
      }
      if (src[j] == ';') {
        semi = j;
        break;
      }
    }
    if (semi == std::string_view::npos) {
      out->push_back('&');
      ++i;
      continue;
    }
    const std::string_view ent = src.substr(i + 1, semi - i - 1);
    char repl = 0;
    if (ent == "amp") {
      repl = '&';
    } else if (ent == "lt") {
      repl = '<';
    } else if (ent == "gt") {
      repl = '>';
    } else if (ent == "quot") {
      repl = '"';
    } else if (ent == "apos") {
      repl = '\'';
    }
    if (repl != 0) {
      out->push_back(repl);
      i = semi + 1;
      continue;
    }
    if (!ent.empty() && ent.front() == '#') {
      std::uint32_t cp = 0;
      bool ok = false;
      if (ent.size() >= 2 && ent[1] == 'x') {
        // Hex numeric reference: &#xNN;.
        ok = ent.size() > 2;
        for (std::size_t j = 2; j < ent.size() && ok; ++j) {
          const char d = ent[j];
          const int digit = strings::hex_digit_value(d);
          if (digit < 0) {
            ok = false;
            break;
          }
          const std::uint32_t v = static_cast<std::uint32_t>(digit);
          if (cp > (0x10FFFFU >> 4U) || (cp == (0x10FFFFU >> 4U) && v > (0x10FFFFU & 0xFU))) {
            ok = false;
            break;
          }
          cp = (cp << 4U) | v;
        }
      } else {
        // Decimal numeric reference: &#N;.
        ok = ent.size() > 1;
        for (std::size_t j = 1; j < ent.size() && ok; ++j) {
          const char d = ent[j];
          if (!strings::is_ascii_digit(d)) {
            ok = false;
            break;
          }
          const std::uint32_t v = static_cast<std::uint32_t>(d - '0');
          if (cp > (0x10FFFFU / 10U) || (cp == (0x10FFFFU / 10U) && v > (0x10FFFFU % 10U))) {
            ok = false;
            break;
          }
          cp = cp * 10U + v;
        }
      }
      // Empty for a surrogate or out-of-range value: the reference stays verbatim.
      const std::string encoded = ok ? encode_utf8_scalar(cp) : std::string();
      if (!encoded.empty()) {
        out->append(encoded);
        i = semi + 1;
        continue;
      }
    }
    // Unknown entity: pass through verbatim.
    out->append(src.data() + i, semi - i + 1);
    i = semi + 1;
  }
}

void DecodeAttributeInto(std::string_view src, std::string* out) {
  DecodeXmlInto(src, out, XmlNormalization::kAttribute);
}

void DecodeTextRunInto(std::string_view src, TextRunKind kind, std::string* out) {
  DecodeXmlInto(src, out, kind == TextRunKind::kCdata ? XmlNormalization::kCdata : XmlNormalization::kPcdata);
}

// ---------------------------------------------------------------------------
// Element skip / cell / row / sheetData walkers.
// ---------------------------------------------------------------------------

/// Reads the next child element header inside an already-open parent.
/// Character data and non-element markup between the children are consumed
/// transparently: the DOM path reaches `<row>` / `<c>` / `<v>` by name, so
/// a stray text node under one of their parents contributes nothing there
/// and may not fail the sheet here either.
bool ReadChildHeader(const char* begin, const char* end, const char** p, Error* err, TagHeader* out,
                     std::size_t* lt_off) {
  while (true) {
    while (*p < end && **p != '<') {
      ++(*p);
    }
    if (*p >= end) {
      *err = MakeXmlParseError(static_cast<std::size_t>(*p - begin), "unterminated parent element");
      return false;
    }
    *lt_off = static_cast<std::size_t>(*p - begin);
    ++(*p);  // past '<'
    if (*p < end && (**p == '?' || **p == '!')) {
      Error sub{};
      if (!SkipMarkupNonElement(end, p, *lt_off, &sub)) {
        *err = sub;
        return false;
      }
      continue;
    }
    return ParseTagHeader(begin, end, p, out, err);
  }
}

/// Skips an element whose opening header has just been consumed (and is
/// not self-closing). `*p` is at the byte after `>`. The skip is
/// depth-counted so nested elements are walked in O(content) time
/// without decoding their children. Close tags are not matched by name,
/// as pugixml tolerates foreign nesting; the outer scanner only needs to
/// return to the surrounding context.
bool SkipUntilClose(const char* begin, const char* end, const char** p, Error* err) {
  std::size_t depth = 1;
  while (depth > 0) {
    TagHeader header;
    std::size_t lt_off = 0;
    if (!ReadChildHeader(begin, end, p, err, &header, &lt_off)) {
      return false;
    }
    if (header.is_end_tag) {
      --depth;
    } else if (!header.self_closing) {
      ++depth;
    }
  }
  return true;
}

/// `ReadChildHeader` for a loop over `parent`'s children, in `parent`'s
/// namespace scope: sets `*closed` when the header is `parent`'s end tag, and
/// fails on any other close tag.
bool ReadChildOrClose(const char* begin, const char* end, const char** p, const TagHeader& parent,
                      NamespaceScope* scope, Error* err, TagHeader* child, bool* closed) {
  std::size_t lt_off = 0;
  if (!ReadChildHeader(begin, end, p, err, child, &lt_off)) {
    return false;
  }
  EnterScope(scope, parent.scope_end, child);
  *closed = child->is_end_tag;
  if (*closed && child->name != parent.name) {
    *err = MakeXmlParseError(lt_off, "unexpected close tag inside parent");
    return false;
  }
  return true;
}

/// State carried across the per-cell scan so allocations amortise:
///   * `decoded_value`  - holds XML-decoded / normalized `<v>` body.
///   * `inline_string`  - holds the concatenation of `<is><t>` /
///                        `<is><r><t>` payloads.
///   * `decoded_formula` - holds the XML-decoded / normalized `<f>` body
///                         when processing is required. Kept distinct from
///                         the others so `record->formula` and
///                         `record->value` can coexist for the rare
///                         well-formed input that has both (e.g. a
///                         hand-rolled `t="inlineStr"` cell with an
///                         `<f>` child).
///   * `ooxml_formula` and `ooxml_value` - hold the OOXML-decoded versions of
///     their slots when an `_xHHHH_` escape is present, keeping the original
///     XML-decoded views valid until conversion is complete.
struct CellScratch {
  NamespaceScope* ns = nullptr;  // set for a part that respells a namespace
  std::string decoded_value;
  std::string inline_string;
  std::string inline_string_runs;
  std::string inline_decoded_text;
  std::string inline_decoded_attr;
  std::string decoded_formula;
  std::string ooxml_value;
  std::string ooxml_formula;
  /// One run per `<rPh>` block encountered while scanning an `<is>`
  /// body, each carrying the surface-text span its kana covers. Cleared
  /// at the start of each `ScanInlineString` call.
  std::vector<PhoneticRun> inline_string_phonetic;
  PhoneticProperties inline_string_phonetic_props;
  bool inline_string_phonetic_pr_present = false;
  /// The `<r>` runs of the `<is>`; cleared with the phonetic runs.
  std::vector<TextRun> inline_string_format;
  /// Scratch buffers for entity-decoded / normalized semantic attributes.
  /// Every simultaneously exposed view has a distinct backing string: the
  /// three `<c>` attributes, the three `<f>` attributes, and the four row
  /// override attributes. The row number has its own slot as well because
  /// it is decoded before the row callback dispatches.
  std::string c_attr_r;
  std::string c_attr_t;
  std::string c_attr_s;
  std::string c_attr_cm;
  std::string c_attr_ph;
  std::string c_attr_vm;
  std::string f_attr_t;
  std::string f_attr_si;
  std::string f_attr_ref;
  std::string f_attr_dt[9];
  std::string row_attr_r;
  std::string row_attr_ht;
  std::string row_attr_hidden;
  std::string row_attr_custom_height;
  std::string row_attr_outline_level;
  std::string row_attr_ph;
  std::string row_attr_collapsed;
  std::string row_attr_thick_top;
  std::string row_attr_thick_bottom;
  std::string row_attr_custom_format;
  std::string row_attr_style;
};

/// Reads the body of the `<t>` whose header is `t` and appends its decoded OOXML text.
bool AppendInlineText(const char* begin, const char* end, const char** p, const TagHeader& t, std::string* destination,
                      CellScratch* scratch, Error* err) {
  std::string_view text;
  if (!ReadElementText(begin, end, p, t.qname, &scratch->inline_decoded_text, &text, err)) {
    return false;
  }
  // `_xHHHH_` is plain text, not an entity, so it is decoded here as on the DOM path.
  AppendOoxmlTextUnescaped(*destination, text);
  return true;
}

bool SkipChildElement(const char* begin, const char* end, const char** p, const TagHeader& child, Error* err) {
  return child.self_closing || SkipUntilClose(begin, end, p, err);
}

bool ScanInlineTextChildren(const char* begin, const char* end, const char** p, const TagHeader& parent,
                            std::string* destination, CellScratch* scratch, Error* err) {
  while (true) {
    TagHeader child;
    bool closed = false;
    if (!ReadChildOrClose(begin, end, p, parent, scratch->ns, err, &child, &closed)) {
      return false;
    }
    if (closed) {
      return true;
    }
    if (child.name == "t") {
      if (!child.self_closing && !AppendInlineText(begin, end, p, child, destination, scratch, err)) {
        return false;
      }
    } else if (!SkipChildElement(begin, end, p, child, err)) {
      return false;
    }
  }
}

bool ScanPhoneticRun(const char* begin, const char* end, const char** p, const TagHeader& header, CellScratch* scratch,
                     Error* err) {
  PhoneticRun run;
  run.sb = AttrUintOrDecoded(header, "sb", 0U, &scratch->inline_decoded_attr);
  run.eb = AttrUintOrDecoded(header, "eb", 0U, &scratch->inline_decoded_attr);
  scratch->inline_string_phonetic.push_back(std::move(run));
  return header.self_closing ||
         ScanInlineTextChildren(begin, end, p, header, &scratch->inline_string_phonetic.back().text, scratch, err);
}

/// Reads the `<rPr>` whose header is `parent` with the DOM font decoder, over a copy of its elements. `*readable`
/// turns false when the decoder refuses it.
bool ScanRunProperties(const char* begin, const char* end, const char** p, const TagHeader& parent, TextRun* run,
                       bool* readable, CellScratch* scratch, Error* err) {
  static constexpr const char* kFontAttrNames[] = {"val", "rgb", "theme", "indexed", "auto", "tint"};
  pugi::xml_document doc;
  pugi::xml_node props = doc.append_child("rPr");
  bool closed = parent.self_closing;
  while (!closed) {
    TagHeader child;
    if (!ReadChildOrClose(begin, end, p, parent, scratch->ns, err, &child, &closed)) {
      return false;
    }
    if (closed) {
      break;
    }
    pugi::xml_node copy = props.append_child(std::string(child.name).c_str());
    for (const char* name : kFontAttrNames) {
      if (HasAttr(child, name)) {
        const std::string value(AttrOfDecoded(child, name, &scratch->inline_decoded_attr));
        copy.append_attribute(name).set_value(value.c_str());
      }
    }
    if (!SkipChildElement(begin, end, p, child, err)) {
      return false;
    }
  }
  if (Expected<FontRecord, Error> font = read_font(props)) {
    run->font = std::move(font.value());
  } else {
    *readable = false;
  }
  return true;
}

/// Reads the `<r>` whose header is `parent` into `*run`; `*readable` as in `ScanRunProperties`.
bool ScanInlineRun(const char* begin, const char* end, const char** p, const TagHeader& parent, TextRun* run,
                   bool* readable, CellScratch* scratch, Error* err) {
  while (true) {
    TagHeader child;
    bool closed = false;
    if (!ReadChildOrClose(begin, end, p, parent, scratch->ns, err, &child, &closed)) {
      return false;
    }
    if (closed) {
      return true;
    }
    if (child.name == "t") {
      if (!child.self_closing && !AppendInlineText(begin, end, p, child, &run->text, scratch, err)) {
        return false;
      }
    } else if (child.name == "rPr" && !run->font) {
      if (!ScanRunProperties(begin, end, p, child, run, readable, scratch, err)) {
        return false;
      }
    } else if (!SkipChildElement(begin, end, p, child, err)) {
      return false;
    }
  }
}

void ReadPhoneticProperties(const TagHeader& header, CellScratch* scratch) {
  PhoneticProperties& props = scratch->inline_string_phonetic_props;
  props.font_id = parse_phonetic_font_id(AttrUintOrDecoded(header, "fontId", 0U, &scratch->inline_decoded_attr));
  props.type = parse_phonetic_type(AttrOfDecoded(header, "type", &scratch->inline_decoded_attr));
  props.set_alignment(parse_phonetic_alignment(AttrOfDecoded(header, "alignment", &scratch->inline_decoded_attr)));
  props.font_id_present = HasAttr(header, "fontId") ? 1U : 0U;
  props.type_present = HasAttr(header, "type") ? 1U : 0U;
  props.alignment_present = HasAttr(header, "alignment") ? 1U : 0U;
}

/// Reads `<is> ... </is>` using the DOM reader's direct-child structure:
/// direct `<t>` bodies precede all `<r>/<t>` bodies regardless of input
/// order, while `<rPh>` and the first direct `<phoneticPr>` are retained.
/// Unknown subtrees and nested non-`t` children are skipped whole.
/// The opening `<is>` header has already been consumed; on entry
/// `*p` points just past `>`.
bool ScanInlineString(const char* begin, const char* end, const char** p, const TagHeader& is_header,
                      CellScratch* scratch, Error* err) {
  scratch->inline_string.clear();
  scratch->inline_string_runs.clear();
  scratch->inline_string_phonetic.clear();
  scratch->inline_string_phonetic_props = PhoneticProperties{};
  scratch->inline_string_phonetic_pr_present = false;
  scratch->inline_string_format.clear();
  bool phonetic_props_read = false;
  bool fonts_readable = true;
  while (*p < end) {
    TagHeader header;
    bool closed = false;
    if (!ReadChildOrClose(begin, end, p, is_header, scratch->ns, err, &header, &closed)) {
      return false;
    }
    if (closed) {
      std::vector<TextRun>& runs = scratch->inline_string_format;
      if (!fonts_readable) {
        runs.clear();
      } else if (!runs.empty()) {
        runs.insert(runs.begin(), TextRun{scratch->inline_string, std::nullopt});
        runs = normalized_item_runs(std::move(runs));
      }
      scratch->inline_string.append(scratch->inline_string_runs);
      return true;
    }
    if (header.name == "t") {
      if (!header.self_closing && !AppendInlineText(begin, end, p, header, &scratch->inline_string, scratch, err)) {
        return false;
      }
    } else if (header.name == "r") {
      if (header.self_closing) {
        continue;
      }
      TextRun& run = scratch->inline_string_format.emplace_back();
      if (!ScanInlineRun(begin, end, p, header, &run, &fonts_readable, scratch, err)) {
        return false;
      }
      scratch->inline_string_runs.append(run.text);
    } else if (header.name == "rPh") {
      if (!ScanPhoneticRun(begin, end, p, header, scratch, err)) {
        return false;
      }
    } else if (header.name == "phoneticPr") {
      if (!phonetic_props_read) {
        ReadPhoneticProperties(header, scratch);
        scratch->inline_string_phonetic_pr_present = true;
        phonetic_props_read = true;
      }
      if (!SkipChildElement(begin, end, p, header, err)) {
        return false;
      }
    } else if (!SkipChildElement(begin, end, p, header, err)) {
      return false;
    }
  }
  *err = MakeXmlParseError(0, "unterminated <is>");
  return false;
}

/// Reads a `<c ...>` element to completion, populating `record`. The
/// opening tag has already been parsed into `header`. On a self-closing
/// `<c .../>` we just emit the record with empty `formula` / `value`.
bool ScanCell(const char* begin, const char* end, const char** p, const TagHeader& cell_header, CellRecord* record,
              CellScratch* scratch, Error* err) {
  // Decode r=, t=, s=. Attributes are routed through `AttrOfDecoded` so
  // entity-encoded values (e.g. `r="A&amp;1"`) decode to canonical text
  // before the A1 / type-token validation runs.
  static constexpr std::string_view kCellAttrNames[] = {"r", "t", "s", "cm", "ph", "vm"};
  std::string_view cell_attrs[std::size(kCellAttrNames)];
  AttrsOfRaw(cell_header, kCellAttrNames, cell_attrs);
  const std::string_view r_attr = DecodeAttr(cell_attrs[0], &scratch->c_attr_r);
  if (r_attr.empty()) {
    *err = MakeXmlParseError(cell_header.end_offset, "<c> missing r= attribute");
    return false;
  }
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  if (!a1::parse_a1_ref(r_attr, &row, &col)) {
    std::string ctx("context=sax_xml_reader r=");
    ctx.append(r_attr);
    *err = make_error(FormulonErrorCode::kIoXmlParse, "malformed <c r=...>", std::move(ctx));
    return false;
  }
  record->row = row;
  record->col = col;
  record->t = DecodeAttr(cell_attrs[1], &scratch->c_attr_t);
  record->s = DecodeAttr(cell_attrs[2], &scratch->c_attr_s);
  record->cm = DecodeAttr(cell_attrs[3], &scratch->c_attr_cm);
  record->ph = DecodeAttr(cell_attrs[4], &scratch->c_attr_ph);
  record->vm = DecodeAttr(cell_attrs[5], &scratch->c_attr_vm);
  record->formula = std::string_view{};
  record->f_t = std::string_view{};
  record->has_formula = false;
  record->f_si = std::string_view{};
  record->f_ref = std::string_view{};
  record->f_r1 = record->f_r2 = record->f_dt2d = record->f_dtr = std::string_view{};
  record->f_del1 = record->f_del2 = record->f_ca = record->f_aca = std::string_view{};
  record->value = std::string_view{};
  record->has_value_element = false;
  record->is_inline_string = false;
  record->phonetic = nullptr;
  record->phonetic_props = PhoneticProperties{};
  record->phonetic_pr_present = false;
  record->format_runs = nullptr;

  if (cell_header.self_closing) {
    return true;
  }

  while (*p < end) {
    TagHeader child;
    bool closed = false;
    if (!ReadChildOrClose(begin, end, p, cell_header, scratch->ns, err, &child, &closed)) {
      return false;
    }
    if (closed) {
      return true;
    }
    if (child.name == "f") {
      // Capture the shared/array-formula attributes before handling the
      // body. They are semantic values, so decode and normalize them before
      // exposing the record. A shared-formula follower is self-closing with
      // no body, but its `si` still has to reach the consumer so the group
      // master can be shifted into place.
      static constexpr std::string_view kFormulaAttrNames[] = {"t",    "si",  "ref",  "ca",   "r1",  "r2",
                                                               "dt2D", "dtr", "del1", "del2", "aca", "xml:space"};
      std::string_view f_attrs[std::size(kFormulaAttrNames)];
      AttrsOfRaw(child, kFormulaAttrNames, f_attrs);
      record->has_formula = true;
      record->f_t = DecodeAttr(f_attrs[0], &scratch->f_attr_t);
      record->f_si = DecodeAttr(f_attrs[1], &scratch->f_attr_si);
      record->f_ref = DecodeAttr(f_attrs[2], &scratch->f_attr_ref);
      record->f_ca = DecodeAttr(f_attrs[3], &scratch->f_attr_dt[6]);
      if (record->f_t == "dataTable") {
        record->f_r1 = DecodeAttr(f_attrs[4], &scratch->f_attr_dt[0]);
        record->f_r2 = DecodeAttr(f_attrs[5], &scratch->f_attr_dt[1]);
        record->f_dt2d = DecodeAttr(f_attrs[6], &scratch->f_attr_dt[2]);
        record->f_dtr = DecodeAttr(f_attrs[7], &scratch->f_attr_dt[3]);
        record->f_del1 = DecodeAttr(f_attrs[8], &scratch->f_attr_dt[4]);
        record->f_del2 = DecodeAttr(f_attrs[9], &scratch->f_attr_dt[5]);
      }
      record->f_aca = DecodeAttr(f_attrs[10], &scratch->f_attr_dt[7]);
      if (child.self_closing) {
        continue;
      }
      std::string_view body;
      if (!ReadElementText(begin, end, p, child.qname, &scratch->decoded_formula, &body, err)) {
        return false;
      }
      if (DecodeAttr(f_attrs[11], &scratch->f_attr_dt[8]) != "preserve") {
        body = trim_xml_space(body);
      }
      DecodeOoxmlTextIfPresent(&body, &scratch->ooxml_formula);
      // Strip '=' only after both decodings, so `&#61;1+1` and `_x003D_1+1` match.
      body = strip_formula_prefix(body);
      record->formula = body;
    } else if (child.name == "v") {
      record->has_value_element = true;
      if (child.self_closing) {
        continue;
      }
      if (!ReadElementText(begin, end, p, child.qname, &scratch->decoded_value, &record->value, err)) {
        return false;
      }
      // Only `str` caches carry text escapes; other tokens must reach the lexer verbatim.
      if (record->t == "str") {
        DecodeOoxmlTextIfPresent(&record->value, &scratch->ooxml_value);
      }
    } else if (child.name == "is") {
      if (child.self_closing) {
        record->is_inline_string = true;
        record->value = std::string_view{};
        record->phonetic = nullptr;
        continue;
      }
      if (!ScanInlineString(begin, end, p, child, scratch, err)) {
        return false;
      }
      record->is_inline_string = true;
      record->value = std::string_view(scratch->inline_string);
      record->phonetic = &scratch->inline_string_phonetic;
      record->phonetic_props = scratch->inline_string_phonetic_props;
      record->phonetic_pr_present = scratch->inline_string_phonetic_pr_present;
      record->format_runs = &scratch->inline_string_format;
    } else if (!SkipChildElement(begin, end, p, child, err)) {
      // Unrecognised child of <c>: skip it.
      return false;
    }
  }
  *err = MakeXmlParseError(static_cast<std::size_t>(*p - begin), "unterminated <c>");
  return false;
}

/// Reads a `<row>` element to completion, dispatching `<c>` children
/// through `cb.on_cell`. The opening tag has already been parsed into
/// `header`.
bool ScanRow(const char* begin, const char* end, const char** p, const TagHeader& row_header,
             const SheetSaxCallbacks& cb, CellScratch* scratch, Error* err) {
  // Decode r= (1-based) through the shared strict lexer, so a malformed
  // row number reads here exactly as it does on the DOM path: 0, meaning
  // "no usable row number", which the consumer skips.
  static constexpr std::string_view kRowAttrNames[] = {
      "r", "ht", "hidden",    "customHeight", "outlineLevel", "customFormat",
      "s", "ph", "collapsed", "thickTop",     "thickBot"};
  std::string_view row_attrs[std::size(kRowAttrNames)];
  AttrsOfRaw(row_header, kRowAttrNames, row_attrs);
  std::uint32_t row_1based = 0;
  const std::string_view r_attr = DecodeAttr(row_attrs[0], &scratch->row_attr_r);
  if (!parse_xsd_nonneg_int(r_attr, &row_1based)) {
    row_1based = 0;
  }

  if (cb.on_row_start != nullptr) {
    // Surface the row's override attributes through the same decoded and
    // normalized accessor used for every other semantic attribute. Each
    // value has distinct scratch backing so all four views remain valid at
    // once during the callback.
    RowRecord rec;
    rec.row_1based = row_1based;
    rec.ht = DecodeAttr(row_attrs[1], &scratch->row_attr_ht);
    rec.hidden = DecodeAttr(row_attrs[2], &scratch->row_attr_hidden);
    rec.custom_height = DecodeAttr(row_attrs[3], &scratch->row_attr_custom_height);
    rec.outline_level = DecodeAttr(row_attrs[4], &scratch->row_attr_outline_level);
    rec.custom_format = DecodeAttr(row_attrs[5], &scratch->row_attr_custom_format);
    rec.style = DecodeAttr(row_attrs[6], &scratch->row_attr_style);
    rec.ph = DecodeAttr(row_attrs[7], &scratch->row_attr_ph);
    rec.collapsed = DecodeAttr(row_attrs[8], &scratch->row_attr_collapsed);
    rec.thick_top = DecodeAttr(row_attrs[9], &scratch->row_attr_thick_top);
    rec.thick_bottom = DecodeAttr(row_attrs[10], &scratch->row_attr_thick_bottom);
    auto rs = cb.on_row_start(cb.user_data, rec);
    if (!rs) {
      *err = std::move(rs.error());
      return false;
    }
  }
  const auto finish_row = [&]() {
    if (cb.on_row_end != nullptr) {
      auto re = cb.on_row_end(cb.user_data, row_1based);
      if (!re) {
        *err = std::move(re.error());
        return false;
      }
    }
    return true;
  };
  if (row_header.self_closing) {
    return finish_row();
  }

  while (*p < end) {
    TagHeader child;
    bool closed = false;
    if (!ReadChildOrClose(begin, end, p, row_header, scratch->ns, err, &child, &closed)) {
      return false;
    }
    if (closed) {
      return finish_row();
    }
    if (child.name == "c") {
      CellRecord rec;
      if (!ScanCell(begin, end, p, child, &rec, scratch, err)) {
        return false;
      }
      if (cb.on_cell != nullptr) {
        auto cr = cb.on_cell(cb.user_data, rec);
        if (!cr) {
          *err = std::move(cr.error());
          return false;
        }
      }
    } else if (!SkipChildElement(begin, end, p, child, err)) {
      // Unrecognised <row> child: skip.
      return false;
    }
  }
  *err = MakeXmlParseError(static_cast<std::size_t>(*p - begin), "unterminated <row>");
  return false;
}

/// Walks `<sheetData>` to completion, dispatching its `<row>` children
/// through the row scanner. The opening `<sheetData>` header has just
/// been parsed. `span`, when not null, receives its children's offsets.
bool ScanSheetData(const char* begin, const char* end, const char** p, const TagHeader& sd_header,
                   const SheetSaxCallbacks& cb, CellScratch* scratch, SheetDataSpan* span, Error* err) {
  if (sd_header.self_closing) {
    return true;
  }
  while (*p < end) {
    TagHeader child;
    bool closed = false;
    if (!ReadChildOrClose(begin, end, p, sd_header, scratch->ns, err, &child, &closed)) {
      return false;
    }
    if (closed) {
      if (span != nullptr) {
        span->children_begin = sd_header.end_offset;
        span->children_end = child.lt_offset;
      }
      return true;
    }
    if (child.name == "row") {
      if (!ScanRow(begin, end, p, child, cb, scratch, err)) {
        return false;
      }
    } else if (!SkipChildElement(begin, end, p, child, err)) {
      return false;
    }
  }
  *err = MakeXmlParseError(static_cast<std::size_t>(*p - begin), "unterminated <sheetData>");
  return false;
}

}  // namespace

Expected<void, Error> scan_sheet_data(ByteSpan xml, const SheetSaxCallbacks& callbacks, SheetDataSpan* sheet_data) {
  if (sheet_data != nullptr) {
    *sheet_data = SheetDataSpan{};
  }
  if (xml.data == nullptr || xml.size == 0) {
    return Expected<void, Error>::Ok();
  }
  const char* begin = reinterpret_cast<const char*>(xml.data);
  const char* end = begin + xml.size;
  const char* p = begin;

  CellScratch scratch;
  NamespaceScope scope;
  if (declares_respelled_namespace(std::string_view(begin, xml.size), kNsSpreadsheetMl)) {
    scratch.ns = &scope;
  }

  // Walk the document until we find <sheetData>, descending into the
  // <worksheet> root rather than skipping it. Non-<sheetData> siblings
  // (dimension, sheetViews, cols, mergeCells, hyperlinks,
  // conditionalFormatting, ...) are skipped opaquely with
  // `SkipUntilClose`, which never invokes the callbacks.
  //
  // The root's name is checked because the DOM path reaches the cells
  // through `sheet_doc.child("worksheet")`: under any other root it reads
  // no cells and reports `kIoSheetCorrupt`, so streaming the same bytes
  // must not quietly succeed with a full grid instead.
  bool descended_into_wrapper = false;
  bool sheet_data_seen = false;
  TagHeader root;
  while (p < end) {
    while (p < end && p[0] != '<') {
      ++p;
    }
    if (p >= end) {
      break;
    }
    const std::size_t lt_off = static_cast<std::size_t>(p - begin);
    ++p;  // past '<'
    if (p < end && (p[0] == '?' || p[0] == '!')) {
      Error sub{};
      if (!SkipMarkupNonElement(end, &p, lt_off, &sub)) {
        return sub;
      }
      continue;
    }
    TagHeader header;
    Error parse_err{};
    if (!ParseTagHeader(begin, end, &p, &header, &parse_err)) {
      return parse_err;
    }
    EnterScope(scratch.ns, descended_into_wrapper ? root.scope_end : 0U, &header);
    if (header.is_end_tag) {
      // Close of the root element (e.g. </worksheet>): done.
      return Expected<void, Error>::Ok();
    }
    if (!descended_into_wrapper) {
      // The first open element is the document root.
      if (header.name != "worksheet") {
        return make_error(FormulonErrorCode::kIoSheetCorrupt, "missing <worksheet> root", "context=sax_xml_reader");
      }
      descended_into_wrapper = true;
      root = header;
      if (header.self_closing) {
        return Expected<void, Error>::Ok();  // <worksheet/>: no cells to stream
      }
      continue;  // walk into the root's children
    }
    if (header.name == "sheetFormatPr" && !sheet_data_seen && callbacks.on_sheet_format != nullptr) {
      RETURN_IF_ERROR(callbacks.on_sheet_format(callbacks.user_data, header.raw_attrs));
    }
    if (header.name == "sheetData") {
      Error sub{};
      if (!ScanSheetData(begin, end, &p, header, callbacks, &scratch, sheet_data_seen ? nullptr : sheet_data, &sub)) {
        return sub;
      }
      sheet_data_seen = true;
      // Continue: there may be siblings (mergeCells, etc.) we just
      // skip past; eventually the root's close tag ends the scan.
      continue;
    }
    // A non-sheetData sibling of <sheetData>: opaquely skip past it.
    Error sub{};
    if (!SkipChildElement(begin, end, &p, header, &sub)) {
      return sub;
    }
  }
  if (!descended_into_wrapper) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "missing <worksheet> root", "context=sax_xml_reader");
  }
  return Expected<void, Error>::Ok();
}

}  // namespace io
}  // namespace formulon

#endif  // !FORMULON_WASM || FORMULON_WASM_ENABLE_SAX
