//
// `<c>` element parser. See cell_parser.h for the public contract.
//
// Implementation notes:
//   * A cached `<v>` follows what Excel reads (parse_cell_bool / _number /
//     _error); a value Excel refuses the file over loads as a blank cell.
//   * Inline-string handling walks the `<is>` element's text nodes in
//     document order, concatenating `<t>` children. Rich-text shape (a
//     sequence of `<r><t>...</t></r>`) is preserved as plain text since
//     this slice has no rich-text storage.
//   * `t="str"` is the legacy formula-result-as-string shape; we treat it
//     identically to `t="inlineStr"` because the cached value is the only
//     thing we need.
//   * `t="d"` (ISO 8601 date string, strict OOXML) is parsed into an Excel
//     serial number so date arithmetic (`A1+1`, `YEAR(A1)`) matches Excel.
//     A body that does not parse as a strict ISO date falls back to `Text`
//     rather than failing the cell, keeping the parser tolerant of
//     non-conforming producers.

#include "io/cell_parser.h"

#include <cmath>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <deque>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "io/xsd_int.h"
#include "phonetic.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "utils/double_parse.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/iso_date.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "value.h"

namespace formulon {
namespace io {
namespace {

/// Thin wrappers over the shared A1 helpers in `utils/a1_ref.h`, preserving
/// the legacy "0 = error" sentinel that the original local helpers used.
/// Excel rows are 1-based so a 0 result is unambiguously an error.
std::uint32_t ParseUintAdvance(std::string_view text, std::size_t* i) {
  std::uint32_t v = 0;
  if (!a1::parse_uint(text, i, &v)) {
    return 0U;
  }
  return v;
}

std::uint32_t ParseColumnLetters(std::string_view text, std::size_t* i) {
  std::uint32_t col = 0;
  if (!a1::parse_column_letters(text, i, &col)) {
    return 0U;
  }
  return col;
}

Error CellRefError(const char* message, std::string_view ref) {
  std::string ctx("context=cell_parser parse_a1=");
  ctx.append(ref);
  return make_error(FormulonErrorCode::kIoSheetCorrupt, message, std::move(ctx));
}

std::string_view TrimXmlSpace(std::string_view text) {
  while (!text.empty() && is_xml_space(text.front())) {
    text.remove_prefix(1);
  }
  while (!text.empty() && is_xml_space(text.back())) {
    text.remove_suffix(1);
  }
  return text;
}

}  // namespace

Expected<std::pair<std::uint32_t, std::uint32_t>, Error> parse_a1(std::string_view ref) {
  if (ref.empty()) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "cell ref: empty", "context=cell_parser parse_a1=<empty>");
  }
  // Reject sheet-qualified or range shapes.
  if (ref.find('!') != std::string_view::npos || ref.find(':') != std::string_view::npos) {
    return CellRefError("cell ref: must not be qualified or a range", ref);
  }
  // Letters of either case and `$` anchors decode to the same cell as the plain upper-case spelling.
  std::size_t i = 0;
  const auto skip_anchor = [&]() {
    if (i < ref.size() && ref[i] == '$') {
      ++i;
    }
  };
  skip_anchor();
  const std::uint32_t col_1based = ParseColumnLetters(ref, &i);
  if (col_1based == 0U) {
    return CellRefError("cell ref: missing or oversized column letters", ref);
  }
  skip_anchor();
  const std::uint32_t row_1based = ParseUintAdvance(ref, &i);
  if (row_1based == 0U) {
    return CellRefError("cell ref: missing or invalid row number", ref);
  }
  if (i != ref.size()) {
    return CellRefError("cell ref: trailing characters", ref);
  }
  // Bounds check: Excel 365 limits.
  if (col_1based > Sheet::kMaxCols || row_1based > Sheet::kMaxRows) {
    return CellRefError("cell ref: out of Excel range", ref);
  }
  return std::pair<std::uint32_t, std::uint32_t>{row_1based - 1U, col_1based - 1U};
}

bool parse_a1_corners(std::string_view a, std::string_view b, MergeRange* out) {
  auto a_rc = parse_a1(a);
  auto b_rc = parse_a1(b);
  if (!a_rc || !b_rc) {
    return false;
  }
  const std::uint32_t r0 = a_rc.value().first;
  const std::uint32_t c0 = a_rc.value().second;
  const std::uint32_t r1 = b_rc.value().first;
  const std::uint32_t c1 = b_rc.value().second;
  out->first_row = (r0 < r1) ? r0 : r1;
  out->first_col = (c0 < c1) ? c0 : c1;
  out->last_row = (r0 < r1) ? r1 : r0;
  out->last_col = (c0 < c1) ? c1 : c0;
  return true;
}

bool parse_a1_range(std::string_view ref, MergeRange* out) {
  const std::size_t colon = ref.find(':');
  if (colon == std::string_view::npos) {
    return parse_a1_corners(ref, ref, out);
  }
  return parse_a1_corners(ref.substr(0, colon), ref.substr(colon + 1), out);
}

bool next_sqref_token(std::string_view sqref, std::size_t* pos, std::string_view* token) {
  std::size_t i = *pos;
  while (i < sqref.size() && is_xml_space(sqref[i])) {
    ++i;
  }
  const std::size_t start = i;
  while (i < sqref.size() && !is_xml_space(sqref[i])) {
    ++i;
  }
  *pos = i;
  if (start == i) {
    return false;
  }
  *token = sqref.substr(start, i - start);
  return true;
}

std::optional<bool> parse_cell_bool(std::string_view v_text) {
  return parse_xsd_bool(TrimXmlSpace(v_text));
}

std::optional<Value> parse_cell_number(std::string_view v_text) {
  const std::string_view text = TrimXmlSpace(v_text);
  if (text.empty() || text.front() == '+') {
    return std::nullopt;
  }
  ParsedDouble parsed = parse_double_prefix(text);
  if (parsed.consumed == 0) {
    return std::nullopt;
  }
  // A mantissa with a trailing point (`5.`) is still the number.
  const std::string_view head = text.substr(0, parsed.consumed);
  if (parsed.consumed < text.size() && text[parsed.consumed] == '.' &&
      head.find_first_of(".eE") == std::string_view::npos) {
    ++parsed.consumed;
  }
  if (parsed.consumed != text.size()) {
    return std::nullopt;
  }
  if (parsed.out_of_range) {
    // Overflow of either sign reads as #NULL!; underflow and subnormals as 0.
    return std::isfinite(parsed.value) ? Value::number(0.0) : Value::error(ErrorCode::Null);
  }
  return Value::number(parsed.value);
}

std::optional<ErrorCode> parse_cell_error(std::string_view v_text) {
  return error_from_display_name(strings::to_ascii_upper(v_text));
}

Expected<ParsedCell, Error> decode_cell_payload(std::string_view t, std::string_view v_text, bool value_present,
                                                bool is_inline_string, std::deque<std::string>& text_storage) {
  // Every value Excel cannot read loads as a blank cell; its formula and style are kept by the caller.
  ParsedCell out;
  if (t == "inlineStr" || is_inline_string || t == "str") {
    if (value_present) {
      text_storage.emplace_back(std::string(v_text));
      out.value = Value::text(text_storage.back());
    }
    return out;
  }
  if (t == "s") {
    // Parse the SST index directly as a 32-bit unsigned integer. Going
    // through `double` here would silently round indices >= 2^24+1 onto
    // even neighbours and surface the wrong shared string. `i` short of the
    // end flags an empty, non-digit or overflowing index.
    std::size_t i = 0;
    const std::uint32_t parsed_idx = ParseUintAdvance(v_text, &i);
    if (value_present && i != 0U && i == v_text.size()) {
      out.is_sst_index = true;
      out.sst_index = parsed_idx;
      out.value = Value::text(std::string_view{});
    }
    return out;
  }
  if (t == "b") {
    if (const std::optional<bool> flag = value_present ? parse_cell_bool(v_text) : std::nullopt) {
      out.value = Value::boolean(*flag);
    }
    return out;
  }
  if (t == "e") {
    if (const std::optional<ErrorCode> code = value_present ? parse_cell_error(v_text) : std::nullopt) {
      out.value = Value::error(*code);
    }
    return out;
  }
  if (t == "d") {
    if (!value_present) {
      out.value = Value::text(std::string_view{});
      return out;
    }
    double serial = 0.0;
    if (date_time::parse_iso_date_serial(v_text, &serial)) {
      out.value = Value::number(serial);
      out.is_iso_date = true;
    } else {
      // Non-conforming producer: keep the raw text rather than failing.
      text_storage.emplace_back(std::string(v_text));
      out.value = Value::text(text_storage.back());
    }
    return out;
  }
  // `n`, and any other `t`, which Excel reads as `n`.
  if (const std::optional<Value> number = value_present ? parse_cell_number(v_text) : std::nullopt) {
    out.value = *number;
  }
  return out;
}

Expected<ParsedCell, Error> parse_cell_element(const pugi::xml_node& node, std::deque<std::string>& text_storage) {
  // r=A1 — required.
  pugi::xml_attribute r_attr = node.attribute("r");
  if (!r_attr) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "cell parser: <c> missing 'r' attribute",
                      "context=cell_parser");
  }
  std::string_view ref = r_attr.value();
  ASSIGN_OR_RETURN(auto rc_or, parse_a1(ref));
  std::uint32_t row = rc_or.first;
  std::uint32_t col = rc_or.second;

  // t= — type.
  std::string_view t = node.attribute("t").value();

  // s= — style index (xf row in xl/styles.xml). Absent or outside the
  // shared non-negative-integer lexical space degrades to the schema
  // default 0: a style index is cosmetic, so rejecting the whole workbook
  // over one malformed value would trade a formatting loss for a load
  // failure. The streaming reader applies the same lexer and the same
  // disposition to the same attribute.
  const std::string_view s_attr = attr_str(node, "s");
  const bool has_explicit_xf = !s_attr.empty();
  std::uint32_t xf_index = 0;
  if (!parse_xsd_nonneg_int(s_attr, &xf_index)) {
    xf_index = 0;
  }

  // <f>...</f> — formula text (leading '=' stripped).
  std::string formula;
  pugi::xml_node f_node = node.child("f");
  if (f_node) {
    ReadFormulaElementText(formula, f_node);
  }

  // <v> / <is> — value. Inline-string concatenation is done eagerly
  // into a scratch buffer so the shared `decode_cell_payload` only
  // sees a flat `string_view`.
  pugi::xml_node v_node = node.child("v");
  pugi::xml_node is_node = node.child("is");
  std::string inline_concat;
  std::string ooxml_text;
  std::string_view v_text;
  bool value_present = false;
  bool is_inline = false;
  if (is_node) {
    is_inline = true;
    value_present = true;
    (void)append_rich_text(is_node, inline_concat);
    v_text = inline_concat;
  } else if (v_node) {
    value_present = true;
    v_text = v_node.text().get();
  }

  // `str` caches still carry `_xHHHH_` escapes here; the SAX path decodes them before this point.
  if (t == "str" && v_node && !is_inline) {
    AppendOoxmlTextUnescaped(ooxml_text, v_text);
    v_text = ooxml_text;
  }

  auto payload_or = decode_cell_payload(t, v_text, value_present, is_inline, text_storage);
  if (!payload_or) {
    // Re-decorate the error context with the cell ref for actionable
    // diagnostics.
    Error e = std::move(payload_or.error());
    if (!ref.empty()) {
      e.context.append(" ref=").append(ref);
    }
    return e;
  }
  ParsedCell out = payload_or.value();
  out.row = row;
  out.col = col;
  out.formula = std::move(formula);
  out.xf_index = xf_index;
  out.has_explicit_xf = has_explicit_xf;
  // Excel drops a formula cell's phonetic flag on load.
  out.show_phonetic = read_xsd_bool(node, "ph", false) && !node.child("f");

  // Capture <rPh> phonetic runs from the inline-string block (when
  // present). SST-referenced cells (t="s") carry their phonetic on the
  // matching <si> in xl/sharedStrings.xml; that path is plumbed through
  // `SharedStringTable::phonetic_for_entries` instead. The runs own
  // their kana, so unlike the cell's surface text they do not borrow
  // from `text_storage`.
  if (is_node) {
    append_phonetic_runs(is_node, out.phonetic_runs);
    out.phonetic_props = read_phonetic_properties(is_node);
    out.phonetic_pr_present = static_cast<bool>(is_node.child("phoneticPr"));
  }
  return out;
}

}  // namespace io
}  // namespace formulon
