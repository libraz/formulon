//
// Implementation of the `xl/workbook.bin` stream writer. See
// `io/xlsb/workbook_bin_writer.h`.

#include "io/xlsb/workbook_bin_writer.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "builtin_defined_names.h"
#include "io/abs_path.h"
#include "io/future_functions.h"
#include "io/sheet_ids.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/name_record_flags.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/ptg.h"
#include "io/xlsb/ptg_targets.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/workbook_bin_writer_internal.h"
#include "io/xlsb/workbook_props_records.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/formula_prefix.h"
#include "parser/parser.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/xsd_bool.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

using detail::RecordNameText;

namespace {

// The BrtACBegin Excel writes around BrtAbsPath15: one ACProductVersion,
// version 0x0F03, fileExtension set.
constexpr std::uint8_t kAbsPathAcBegin[] = {0x01, 0x00, 0x03, 0x0f, 0x00, 0x80};

/// The BrtACBegin / BrtAbsPath15 / BrtACEnd block naming the location's
/// folder (`abs_path_text`), as Excel writes it after BrtWbProp; nothing
/// when the location has no folder.
void emit_abs_path(std::vector<std::uint8_t>& dst, const Workbook& wb) {
  const std::string url = abs_path_text(wb);
  if (url.empty()) {
    return;
  }
  std::vector<std::uint8_t> payload;
  emit_xlwidestring(payload, url);
  emit_record(dst, kAcBegin, ByteSpan{kAbsPathAcBegin, sizeof(kAbsPathAcBegin)});
  emit_record(dst, kBrtAbsPath15, payload);
  emit_empty_record(dst, kAcEnd);
}

}  // namespace

namespace detail {

std::string_view RecordNameText(std::string_view name) {
  if (strings::case_insensitive_starts_with(name, parser::kNamePrefix) &&
      !builtin_name_english(name.substr(parser::kNamePrefix.size())).empty()) {
    name.remove_prefix(parser::kNamePrefix.size());
  }
  return name;
}

}  // namespace detail

namespace {

/// The number of links listed before `BrtSupSelf`: it sits before the first link whose first XTI follows the first
/// self XTI (an unreferenced link counts as following). None when no XTI names this workbook.
std::optional<std::size_t> SelfSupBookSlot(const SheetRangeTable& table) {
  const auto self = std::find_if(table.xti.begin(), table.xti.end(), [](const XtiEntry& e) { return e.book == 0U; });
  if (self == table.xti.end()) {
    return std::nullopt;
  }
  for (std::size_t slot = 0; slot < table.links.size(); ++slot) {
    const auto use =
        std::find_if(table.xti.begin(), table.xti.end(), [slot](const XtiEntry& e) { return e.book == slot + 1U; });
    if (use == table.xti.end() || use > self) {
      return slot;
    }
  }
  return table.links.size();
}

/// The `iSupBook` of an XTI naming `book` when `BrtSupSelf` follows `self_slot` links.
std::uint32_t SupBookOrdinal(const std::optional<std::size_t>& self_slot, std::uint32_t book) {
  if (book == 0U) {
    return static_cast<std::uint32_t>(*self_slot);
  }
  return book - 1U + (self_slot && book - 1U >= *self_slot ? 1U : 0U);
}

}  // namespace

std::vector<std::uint32_t> chart_book_places(const SheetRangeTable& sheet_ranges) {
  const std::optional<std::size_t> self_slot = SelfSupBookSlot(sheet_ranges);
  std::vector<std::uint32_t> places{self_slot ? SupBookOrdinal(self_slot, 0U) + 1U : 0U};
  for (std::size_t k = 0; k < sheet_ranges.links.size(); ++k) {
    const std::uint32_t index = sheet_ranges.links[k].index;
    while (places.size() <= index) {
      places.push_back(static_cast<std::uint32_t>(places.size()));
    }
    places[index] = SupBookOrdinal(self_slot, static_cast<std::uint32_t>(k + 1U)) + 1U;
  }
  return places;
}

namespace {

/// Emits one `BrtExternSheet` record. Byte layout verified against a
/// real Excel-365-produced `xl/workbook.bin` (see `workbook_bin_reader.cpp`'s
/// `DecodeExternSheet`, the decoder counterpart): `count(u32)` followed
/// by `count` entries of `(iSupBook, itabFirst, itabLast)` as three
/// `i32`s each, `iSupBook` indexing the supporting books `BuildWorkbookBin`
/// lists before it.
void EmitExternSheet(std::vector<std::uint8_t>& body, const SheetRangeTable& ranges) {
  std::vector<std::uint8_t> p;
  emit_u32(p, static_cast<std::uint32_t>(ranges.xti.size()));
  const std::optional<std::size_t> self_slot = SelfSupBookSlot(ranges);
  for (const XtiEntry& entry : ranges.xti) {
    emit_u32(p, SupBookOrdinal(self_slot, entry.book));
    emit_u32(p, static_cast<std::uint32_t>(entry.first));
    emit_u32(p, static_cast<std::uint32_t>(entry.last));
  }
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet), p);
}

/// Emits one `BrtName` record. Byte layout verified against a real
/// Excel-365-produced `xl/workbook.bin` (see `workbook_bin_reader.cpp`'s
/// `DecodeWorkbookNames`, the decoder counterpart):
///   flags (u32: fHidden 0x1, fFunc 0x2, fProc 0x8, fCalcExp 0x10,
///   fGrp bits 6-14, fFutureFunction 0x20000) + chKey (u8) + itab (i32, `-1` = workbook
///   scope) + cch (u32) + cch x UTF-16LE name + cce (u32) + cce bytes rgce +
///   cb (u32) + cb bytes rgcb + the trailing strings.
/// `formula` is the name's own bare expression text (no leading `=`,
/// matching `<definedName>`'s XML text content); an empty string emits
/// a zero-length `rgce` (the hidden future-function / LET-parameter
/// placeholders this writer registers carry no real formula body — real
/// Excel stores a `#NAME?` placeholder there, which is not required for
/// this writer's own reader to round-trip the name table). For a placeholder,
/// `calc_exp` is the `fCalcExp` bit an `.xlsb` source declared it with; empty
/// keeps the bit Excel gives a newly declared one.
/// BrtName fields held among a `<definedName>`'s unmodelled attributes.
struct NameRecordAttrs {
  std::uint32_t flags = 0;  // fPublished, fWorkbookParam
  std::uint16_t function_group = 0;
  std::uint8_t ch_key = 0;
  std::uint32_t unwritten = 0;  // attributes BrtName has no field for
};

NameRecordAttrs ParseNameRecordAttrs(std::string_view extra_attrs) {
  NameRecordAttrs out;
  if (extra_attrs.empty()) {
    return out;
  }
  std::string xml = "<n";
  xml.append(extra_attrs);
  xml.append("/>");
  pugi::xml_document doc;
  if (!doc.load_buffer(xml.data(), xml.size())) {
    out.unwritten = 1;
    return out;
  }
  for (const pugi::xml_attribute& attr : doc.document_element().attributes()) {
    const std::string_view key = attr.name();
    const std::string_view value = attr.value();
    // A malformed or out-of-range group reads as one past the mask, so it counts as unwritten.
    const std::uint32_t group =
        key == "functionGroupId" ? parse_xml_u32_attr_strict(attr).value_or(kBrtNameGroupMask + 1U) : 0U;
    if (key == "publishToServer") {
      out.flags |= read_xsd_bool(attr, false) ? kBrtNameFlagPublished : 0U;
    } else if (key == "workbookParameter") {
      out.flags |= read_xsd_bool(attr, false) ? kBrtNameFlagWorkbookParam : 0U;
    } else if (key == "functionGroupId" && group <= kBrtNameGroupMask) {
      out.function_group = static_cast<std::uint16_t>(group);
    } else if (key == "shortcutKey" && value.size() == 1U && static_cast<unsigned char>(value[0]) < 0x80U) {
      // chKey is one byte; a key outside ASCII has no encoding in it.
      out.ch_key = static_cast<std::uint8_t>(value[0]);
    } else if (!is_namespace_declaration(key)) {
      ++out.unwritten;
    }
  }
  return out;
}

Expected<void, Error> EmitName(std::vector<std::uint8_t>& body, const std::string& name, std::string_view formula,
                               std::int32_t itab, bool hidden, std::optional<bool> calc_exp, NameMacroKind macro_kind,
                               bool macro_future_function, std::uint16_t function_group, std::string_view comment,
                               std::string_view extra_attrs, const std::vector<std::string>& sheet_names,
                               const SheetRangeTable& sheet_ranges, const NameTable& name_table, ExcelHost host) {
  // Names carrying Excel's hidden storage prefixes are not ordinary
  // defined names: `_xlfn.<FN>` registers a post-2007 "future function"
  // and `_xlpm.<param>` a LET / LAMBDA parameter. Real Excel stores each
  // with a specific flag word (fHidden | fFunc | fFutureFunction for the
  // former, the proc-parameter flags for the latter), a PtgErr(#NAME?)
  // placeholder body, and five trailing null strings. A cell's future-
  // function call resolves through the matching BrtName's ilbl, so these
  // flags and the placeholder body must match Excel byte-for-byte or the
  // callee shows up as #NAME? on load. A prefixed name Excel does not know
  // (`_xlfn.FOOBAR`) is an ordinary undefined-name stub instead.
  const bool is_param =
      strings::starts_with(name, parser::kParamPrefix) || strings::starts_with(name, parser::kOptionalParamPrefix);
  const bool is_function_value = strings::starts_with(name, parser::kEtaPrefix);
  std::string_view callee(name);
  const bool xlfn = strings::starts_with(callee, parser::kFnPrefix);
  callee.remove_prefix(xlfn ? parser::kFnPrefix.size() : 0U);
  if (strings::starts_with(callee, parser::kWsPrefix)) {
    callee.remove_prefix(parser::kWsPrefix.size());
  }
  const bool is_future_fn = xlfn && (has_storage_prefix(callee) || DeclaresHiddenNameOnly(callee));
  const bool is_placeholder = is_param || is_future_fn || is_function_value;
  std::uint32_t flags;
  std::string_view text(name);
  const NameRecordAttrs attrs = ParseNameRecordAttrs(extra_attrs);
  // Every placeholder is a hidden fFutureFunction macro name.
  constexpr std::uint32_t kPlaceholder = kBrtNameFlagFutureFunction | kBrtNameFlagProc | kBrtNameFlagHidden;
  if (is_param) {
    flags = kPlaceholder | kBrtNameFlagCalcExp;
  } else if (is_function_value) {
    flags = kPlaceholder;
  } else if (is_future_fn) {
    flags = kPlaceholder | kBrtNameFlagFunc;
  } else {
    flags = (hidden ? kBrtNameFlagHidden : 0U) | attrs.flags;
    const std::uint16_t group = function_group != 0U ? function_group : attrs.function_group;
    flags |= (static_cast<std::uint32_t>(group) & kBrtNameGroupMask) << kBrtNameGroupShift;
    if (macro_kind != NameMacroKind::kNone) {
      flags |= kBrtNameFlagProc;
      flags |= macro_kind == NameMacroKind::kFunction ? kBrtNameFlagFunc : 0U;
      flags |= macro_future_function ? kBrtNameFlagFutureFunction : 0U;
    }
    // A built-in is stored as its English name with fBuiltin, without the `_xlnm.` prefix.
    text = RecordNameText(name);
    if (text.size() != name.size()) {
      flags |= kBrtNameFlagBuiltin;
    }
  }
  if (is_placeholder && calc_exp.has_value()) {
    flags = (flags & ~kBrtNameFlagCalcExp) | (*calc_exp ? kBrtNameFlagCalcExp : 0U);
  }
  std::vector<std::uint8_t> p;
  emit_u32(p, flags);  // grbit (flags word)
  emit_u8(p, attrs.ch_key);
  emit_u32(p, static_cast<std::uint32_t>(itab));
  emit_xlwidestring(p, text);
  if (is_placeholder) {
    emit_u32(p, 2);  // cce
    emit_u8(p, kPtgErr);
    emit_u8(p, static_cast<std::uint8_t>(ooxml_code(ErrorCode::Name)));
    emit_u32(p, 0);  // cb
  } else if (formula.empty()) {
    emit_u32(p, 0);  // cce
    emit_u32(p, 0);  // cb
  } else {
    Arena arena;
    parser::Parser parser(formula, arena, parser::name_body_options());
    parser::AstNode* root = parser.parse();
    if (root == nullptr || !parser.errors().empty()) {
      return make_error(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                        "xlsb writer: defined-name formula failed to parse for Ptg encoding",
                        std::string("context=xlsb_writer name=") + name);
    }
    if (calc_exp.value_or(false)) {
      p[0] |= static_cast<std::uint8_t>(kBrtNameFlagCalcExp);
    }
    // A defined-name body's root reference stays reference class.
    ASSIGN_OR_RETURN(
        const EncodedFormula encoded,
        encode_ptgs(*root, sheet_names, sheet_ranges, name_table, PtgRootClass::kReference, host, std::nullopt,
                    PtgEvaluation::kDynamicArray, NameShapes(), strip_formula_prefix(formula)));
    emit_cell_parsed_formula(p, encoded.rgce, encoded.rgcb);
  }
  // Trailing BrtName strings ([MS-XLSB] §2.4.649). Excel rejects a
  // BrtName that stops after the formula. A plain defined name carries
  // just the comment (a null `XLNullableWideString` when absent, matching
  // Excel's own encoding for a name whose Name Manager "Comment" field
  // was never set -- not a zero-length string); a future-function /
  // proc-parameter placeholder carries five strings (comment plus four
  // further unused strings, always null -- these are internal storage
  // artifacts with no Name Manager entry a comment could attach to),
  // matching real Excel output.
  if (is_placeholder) {
    for (int i = 0; i < 5; ++i) {
      emit_xlnullablewidestring(p, std::nullopt);
    }
  } else {
    emit_xlnullablewidestring(p, comment.empty() ? std::nullopt : std::make_optional(comment));
    // A macro name carries four more strings, null in Excel's saves; a record without them does not open.
    for (int i = 0; macro_kind != NameMacroKind::kNone && i < 4; ++i) {
      emit_xlnullablewidestring(p, std::nullopt);
    }
  }
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtName), p);
  return Expected<void, Error>::Ok();
}

}  // namespace

std::uint32_t unwritten_name_attrs(const DefinedName& name) {
  return ParseNameRecordAttrs(name.extra_attrs).unwritten;
}

// ---------------------------------------------------------------------------
// Workbook stream (xl/workbook.bin)
// ---------------------------------------------------------------------------

Expected<std::vector<std::uint8_t>, Error> BuildWorkbookBin(const Workbook& wb,
                                                            const std::vector<OrderedName>& ordered_names,
                                                            const std::vector<NameShape>& shapes,
                                                            const SheetRangeTable& sheet_ranges,
                                                            const std::vector<std::string>& sheet_names,
                                                            const std::vector<std::string>& link_rel_ids) {
  std::vector<std::uint8_t> body;
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginBook));

  // File version and workbook properties precede the sheet bundle.
  emit_file_version(body, wb.file_version_xml());
  // Excel places the file-sharing records between BrtFileVersion and BrtWbProp.
  RETURN_IF_ERROR(emit_file_sharing(body, wb.file_sharing_xml()));
  // A `<workbookPr>` attribute without a field is reported by the writer.
  emit_wb_prop(body, wb.workbook_pr_xml(), wb.date1904());
  emit_abs_path(body, wb);
  // Excel places the protection records between BrtWbProp and the views.
  RETURN_IF_ERROR(emit_book_protection(body, wb.workbook_protection_xml()));
  // The first window's itabCur is the active sheet, which must be a
  // tab-selected one; a mismatch made Excel show every tab selected.
  emit_book_views(body, wb.book_views_xml(), wb.active_sheet(), wb.sheet_count());

  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginBundleShs));
  const std::vector<std::uint32_t> sheet_ids = assign_sheet_ids(wb);
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    // BrtBundleSh ([MS-XLSB] §2.4.304):
    //   hsState    : u32 (0 = visible, 1 = hidden, 2 = very hidden)
    //   iTabID     : u32 (sheet id)
    //   strRelID   : XLNullableWideString
    //   strName    : XLWideString
    std::vector<std::uint8_t> p;
    // `SheetVisibility` is numbered to match `hsState`, so the model state
    // is the field value.
    const auto hs_state = static_cast<std::uint32_t>(wb.sheet(i).view().visibility());
    emit_u32(p, hs_state);      // hsState
    emit_u32(p, sheet_ids[i]);  // iTabID
    const std::string rid = rel_id_text(i + 1U);
    emit_xlnullablewidestring(p, std::optional<std::string_view>{rid});
    emit_xlwidestring(p, wb.sheet(i).name());
    emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBundleSh), p);
  }
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndBundleShs));

  // BrtExternSheet: every distinct sheet-qualified reference span this
  // workbook's formulas need an `ixti` for (single- and multi-sheet
  // alike; see `BuildNameAndSheetRangeTables`'s doc comment for why both share
  // this one table). Omitted entirely when no formula uses a qualified
  // reference and there is no external link or add-in call, matching the fallback the
  // reader's `sheet_for_ixti` / `sheet_range_for_ixti` already implement
  // for that case.
  //
  // The record MUST be wrapped in the externals block: a bare
  // `BrtExternSheet` outside `BrtBeginExternals ... BrtEndExternals` is an
  // out-of-place record that makes Excel reject the package. The block lists
  // the supporting books in Excel's order: existing links and `BrtSupSelf`
  // at its retained slot, then each add-in supporting book and its names.
  // Every external link is listed, referenced or not, so a reload finds each
  // part. Retained XTIs keep their slots; new XTIs follow them.
  if (!sheet_ranges.xti.empty() || !link_rel_ids.empty()) {
    emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBeginExternals));
    const std::optional<std::size_t> self_slot = SelfSupBookSlot(sheet_ranges);
    const auto emit_self = [&] { emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupSelf)); };
    for (std::size_t k = 0; k < link_rel_ids.size(); ++k) {
      if (self_slot && *self_slot == k) {
        emit_self();
      }
      const std::string& rel_id = link_rel_ids[k];
      std::vector<std::uint8_t> p;
      emit_xlwidestring(p, rel_id);
      emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupBookSrc), p);
    }
    if (self_slot && *self_slot >= link_rel_ids.size()) {
      emit_self();
    }
    for (const auto& names : sheet_ranges.addin_books) {
      emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddin));
      for (const std::string& name : names) {
        std::vector<std::uint8_t> p;
        emit_xlwidestring(p, name);
        emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName), p);
      }
    }
    EmitExternSheet(body, sheet_ranges);
    emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternals));
  }

  // BrtName table: every genuine defined name (hidden per its own OOXML
  // `hidden` flag) followed by every future-function callee / defined
  // name `collect_ptg_names` needed a `PtgName` reference for that
  // wasn't already a defined name (the `_xlfn.` / `_xlpm.` records
  // hidden, a stub for an undefined name not). `ordered_names` is built once by `BuildOrderedNames`
  // and shared with every sheet's cell encoder so `ilbl` assignments
  // stay consistent workbook-wide. A defined name's slot names its entry
  // by `defined_index`, so every defined name emits exactly one record at
  // the `ilbl` the encoder assigned it.
  //
  // A name's own formula resolves other names from the scope the name
  // itself lives in, the same rule a cell formula follows, so each entry
  // encodes against a table built for its `local_sheet_id`. The tables
  // are memoized per scope: workbooks routinely carry many names in the
  // same scope and each table is a full pass over the name list.
  std::unordered_map<std::int32_t, NameTable> scoped_tables;
  auto table_for_scope = [&](std::int32_t scope_sheet_id) -> const NameTable& {
    auto it = scoped_tables.find(scope_sheet_id);
    if (it == scoped_tables.end()) {
      it = scoped_tables.emplace(scope_sheet_id, BuildNameTableForScope(wb, ordered_names, scope_sheet_id)).first;
    }
    return it->second;
  };
  // A placeholder the source declared keeps the `fCalcExp` bit it was read with, matched case-insensitively; any other
  // takes the bit its first occurrence in save order created it with.
  std::unordered_map<std::string, bool> placeholder_marks;
  for (const Workbook::XlsbPlaceholderMark& mark : wb.xlsb_placeholder_marks()) {
    placeholder_marks.emplace(strings::to_ascii_upper(mark.name), mark.calc_exp);
  }
  for (std::size_t i = 0; i < ordered_names.size(); ++i) {
    if (const std::optional<std::size_t> k = ordered_names[i].defined_index; k.has_value()) {
      const DefinedName& dn = wb.defined_names()[*k];
      RETURN_IF_ERROR(EmitName(body, dn.name, dn.formula, dn.local_sheet_id, dn.hidden, shapes[*k].calc_exp,
                               dn.macro_kind, dn.macro_future_function, dn.function_group, dn.comment, dn.extra_attrs,
                               sheet_names, sheet_ranges, table_for_scope(dn.local_sheet_id), wb.excel_profile().host));
    } else {
      // Placeholders carry no formula body, so the table they are handed is
      // never consulted; the workbook-scope one keeps the call uniform. A
      // stub for an undefined name is not hidden, as Excel saves it.
      const OrderedName& slot = ordered_names[i];
      const auto mark = placeholder_marks.find(strings::to_ascii_upper(slot.name));
      const std::optional<bool> calc_exp =
          mark != placeholder_marks.end() ? std::optional<bool>(mark->second) : slot.calc_exp;
      RETURN_IF_ERROR(EmitName(body, slot.name, /*formula=*/{}, slot.itab, /*hidden=*/false, calc_exp,
                               NameMacroKind::kNone, /*macro_future_function=*/false, /*function_group=*/0U,
                               /*comment=*/{}, /*extra_attrs=*/{}, sheet_names, sheet_ranges, table_for_scope(-1),
                               wb.excel_profile().host));
    }
  }

  // BrtCalcProp follows the BrtName table; omitted like a default `<calcPr>`.
  const XlsbCalcProps calc_props = calc_props_for_save(wb);
  if (!calc_props_are_default(calc_props)) {
    emit_calc_prop(body, calc_props);
    emit_calc_features(body, wb.calc_features());
  }

  // The Compatibility Version stamp in its own FRT block, last before BrtEndBook, as Excel writes it.
  if (const std::optional<std::uint32_t> version = wb.compatibility_stamp(); version.has_value()) {
    emit_frt_begin(body, kWorkbookCompatibilityVersionFrt);
    std::vector<std::uint8_t> payload;
    emit_u32(payload, 0U);
    emit_u32(payload, wb.compatibility_warn_below().value_or(0U));
    emit_u32(payload, *version);
    emit_record(body, kWorkbookCompatibilityVersion, payload);
    emit_empty_record(body, kFrtEnd);
  }
  emit_empty_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndBook));
  return body;
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
