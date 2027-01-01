//
// Implementation of the `xl/workbook.bin` global-record decoders. See
// `io/xlsb/workbook_bin_reader.h`.

#include "io/xlsb/workbook_bin_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "builtin_defined_names.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/name_record_flags.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/record.h"
#include "io/xml_utils.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {

namespace {

/// Progress through the calc-features FRT block. A close before any block
/// is ignored; anything else out of shape makes the block not decoded.
enum class CalcFeaturesState { kNone, kStrayEnd, kOpen, kClosed, kBad };

}  // namespace

void ApplyWorkbookBinInfo(const WorkbookBinInfo& info, Workbook& wb) {
  wb.set_date1904(info.date1904);
  wb.set_workbook_pr_xml(info.workbook_pr_xml);
  wb.set_workbook_protection_xml(info.protection_xml);
  wb.set_file_sharing_xml(info.file_sharing_xml);
  wb.set_book_views_xml(info.book_views_xml);
  wb.set_loaded_abs_path(info.abs_path);
  wb.set_file_version_xml(info.file_version_xml);
  wb.set_calc_features(info.calc_features);
  if (info.has_calc_props) {
    wb.set_calc_mode(info.calc_props.mode);
    wb.set_iterative_options(info.calc_props.iterative);
    wb.mutable_calc_options() = info.calc_props.options;
  } else {
    wb.mutable_calc_options() = CalcOptions{};
  }
}

/// Decodes `xl/workbook.bin` to extract the ordered sheet-bundle list and
/// the workbook globals. Other records are skipped.
Expected<WorkbookBinInfo, Error> DecodeWorkbookBin(const std::vector<std::uint8_t>& body) {
  WorkbookBinInfo info;
  std::string book_views;
  ByteSpan protection_iso{};
  ByteSpan file_sharing_iso{};
  bool protection_iso_unpaired = false;
  bool file_sharing_iso_unpaired = false;
  bool file_version_seen = false;
  bool file_version_not_decoded = false;
  // Each undecodable kind is dropped from the load and reported once.
  bool book_view_not_decoded = false;
  bool calc_prop_not_decoded = false;
  bool book_protection_not_decoded = false;
  bool file_sharing_not_decoded = false;
  const auto report_once = [&info](bool& reported, const char* event) {
    if (!reported) {
      ++info.skipped_feature_count;
      StructuredLog(event).warn();
    }
    reported = true;
  };
  CalcFeaturesState calc_features = CalcFeaturesState::kNone;
  std::vector<std::string> calc_feature_names;
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    if (rec.type == kBrtFileVersion) {
      const bool repeated = file_version_seen;
      file_version_seen = true;
      if (repeated || !decode_file_version(rec.payload, info.file_version_xml)) {
        info.file_version_xml.clear();
        if (!file_version_not_decoded) {
          ++info.skipped_feature_count;
          StructuredLog("xlsb.file_version.not_decoded").warn();
        }
        file_version_not_decoded = true;
      }
      continue;
    }
    if (rec.type == kBeginCalcFeatures) {
      const bool opens = calc_features == CalcFeaturesState::kNone && rec.payload.size == 0U;
      calc_features = opens ? CalcFeaturesState::kOpen : CalcFeaturesState::kBad;
      continue;
    }
    if (rec.type == kCalcFeature) {
      const bool decoded =
          calc_features == CalcFeaturesState::kOpen && decode_calc_feature(rec.payload, calc_feature_names);
      calc_features = decoded ? CalcFeaturesState::kOpen : CalcFeaturesState::kBad;
      continue;
    }
    if (rec.type == kEndCalcFeatures) {
      if (calc_features == CalcFeaturesState::kOpen) {
        const bool closes = rec.payload.size == 0U && !calc_feature_names.empty();
        calc_features = closes ? CalcFeaturesState::kClosed : CalcFeaturesState::kBad;
      } else if (calc_features == CalcFeaturesState::kNone || calc_features == CalcFeaturesState::kStrayEnd) {
        calc_features = CalcFeaturesState::kStrayEnd;
      } else {
        calc_features = CalcFeaturesState::kBad;
      }
      continue;
    }
    if (calc_features == CalcFeaturesState::kOpen && rec.type != kFrtBegin && rec.type != kFrtEnd) {
      calc_features = CalcFeaturesState::kBad;
    }
    if (rec.type == static_cast<std::uint16_t>(XlsbRecordType::BrtWbProp)) {
      // BrtWbProp ([MS-XLSB] 2.4.868): flags, dwThemeVersion, CodeName.
      if (!decode_wb_prop(rec.payload, info.workbook_pr_xml, info.date1904)) {
        return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "workbook.bin: BrtWbProp truncated",
                          kReadXlsbContext);
      }
      continue;
    }
    if (rec.type == kBrtBookView) {
      // BrtBookView ([MS-XLSB] 2.4.313): one `<workbookView>` each.
      if (!decode_book_view(rec.payload, book_views)) {
        report_once(book_view_not_decoded, "xlsb.book_view.not_decoded");
      }
      continue;
    }
    if (rec.type == kBrtCalcProp) {
      info.has_calc_props = decode_calc_prop(rec.payload, info.calc_props);
      if (!info.has_calc_props) {
        report_once(calc_prop_not_decoded, "xlsb.calc_prop.not_decoded");
      }
      continue;
    }
    if (rec.type == kBrtAbsPath15) {
      ByteSpan p = rec.payload;
      if (auto url = read_xlwidestring(p); url) {
        info.abs_path = std::move(url.value());
      }
      continue;
    }
    if (rec.type == kBrtBookProtectionIso) {
      protection_iso = rec.payload;
      protection_iso_unpaired = true;
      continue;
    }
    if (rec.type == kBrtBookProtection) {
      protection_iso_unpaired = false;
      if (!decode_book_protection(rec.payload, protection_iso, info.protection_xml)) {
        info.protection_xml.clear();
        report_once(book_protection_not_decoded, "xlsb.book_protection.not_decoded");
      }
      continue;
    }
    if (rec.type == kBrtFileSharingIso) {
      file_sharing_iso = rec.payload;
      file_sharing_iso_unpaired = true;
      continue;
    }
    if (rec.type == kBrtFileSharing) {
      file_sharing_iso_unpaired = false;
      if (!decode_file_sharing(rec.payload, file_sharing_iso, info.file_sharing_xml)) {
        info.file_sharing_xml.clear();
        report_once(file_sharing_not_decoded, "xlsb.file_sharing.not_decoded");
      }
      continue;
    }
    if (rec.type != static_cast<std::uint16_t>(XlsbRecordType::BrtBundleSh)) {
      continue;
    }
    // BrtBundleSh ([MS-XLSB] §2.4.304):
    //   hsState    : u32 (visibility)
    //   iTabID     : u32
    //   strRelID   : XLNullableWideString
    //   strName    : XLWideString
    ByteSpan p = rec.payload;
    // hsState: 0 = visible, 1 = hidden, 2 = very hidden.
    ASSIGN_OR_RETURN(auto hs_state, read_u32(p));
    ASSIGN_OR_RETURN(auto tab_id, read_u32(p));
    ASSIGN_OR_RETURN(auto rid, read_xlnullablewidestring(p));
    ASSIGN_OR_RETURN(auto name, read_xlwidestring(p));
    SheetBundleEntry entry;
    entry.rid = std::move(rid);
    entry.tab_id = tab_id;
    entry.name = std::move(name);
    // An hsState outside the three defined values is not a visibility this
    // model can name; treat anything non-zero it cannot place as plain
    // hidden, which is the conservative direction (the sheet stays out of
    // sight rather than appearing unbidden).
    switch (hs_state) {
      case 0U:
        entry.visibility = SheetVisibility::kVisible;
        break;
      case 2U:
        entry.visibility = SheetVisibility::kVeryHidden;
        break;
      default:
        entry.visibility = SheetVisibility::kHidden;
        break;
    }
    info.sheets.push_back(std::move(entry));
  }
  // An Iso record no legacy record follows is decoded on its own.
  if (protection_iso_unpaired && !decode_book_protection_iso(protection_iso, info.protection_xml)) {
    info.protection_xml.clear();
    report_once(book_protection_not_decoded, "xlsb.book_protection.not_decoded");
  }
  if (file_sharing_iso_unpaired && !decode_file_sharing_iso(file_sharing_iso, info.file_sharing_xml)) {
    info.file_sharing_xml.clear();
    report_once(file_sharing_not_decoded, "xlsb.file_sharing.not_decoded");
  }
  if (calc_features == CalcFeaturesState::kClosed) {
    info.calc_features = std::move(calc_feature_names);
  } else if (calc_features == CalcFeaturesState::kOpen || calc_features == CalcFeaturesState::kBad) {
    ++info.skipped_feature_count;
    StructuredLog("xlsb.calc_features.not_decoded").warn();
  }
  if (!book_views.empty()) {
    info.book_views_xml = "<bookViews>" + book_views + "</bookViews>";
  }
  if (info.sheets.empty()) {
    return make_error(FormulonErrorCode::kIoXlsbCorrupt, "workbook.bin: no BrtBundleSh records",
                      "context=xlsb_reader part=xl/workbook.bin");
  }
  return info;
}

namespace {

/// BrtName fixed header: flags (u32), chKey (u8), itab (u32).
constexpr std::size_t kBrtNameHeaderBytes = 9;
constexpr std::size_t kBrtNameItabOffset = 5;

struct BrtNameHeader {
  std::uint32_t flags = 0;
  std::uint8_t ch_key = 0;
  std::uint32_t itab = 0;
};

/// Consumes the fixed BrtName header from `p`; false when it is truncated.
bool ReadBrtNameHeader(ByteSpan& p, BrtNameHeader& out) {
  if (p.size < kBrtNameHeaderBytes) {
    return false;
  }
  out.flags = load_u32(p.data);
  out.ch_key = p.data[4];
  out.itab = load_u32(p.data + kBrtNameItabOffset);
  p.data += kBrtNameHeaderBytes;
  p.size -= kBrtNameHeaderBytes;
  return true;
}

/// True when `name` carries one of Excel's hidden storage prefixes, i.e.
/// the record is a `_xlfn.<FN>` future-function, `_xlpm.<param>`
/// LET / LAMBDA-parameter or `_xleta.<FN>` function-value placeholder
/// rather than a user-visible defined
/// name. Matched case-insensitively, the same way `ptg_reader.cpp`
/// resolves these names during Ptg decode.
///
/// This is deliberately NOT the `fHidden` bit: Excel sets `fHidden` on
/// the placeholders, but it also sets it on an ordinary defined name the
/// user chose to hide from the Name Manager, and both this reader's
/// writer counterpart and Excel itself store the two the same way.
bool IsStoragePlaceholderName(std::string_view name) {
  constexpr std::string_view kPrefixes[] = {parser::kFnPrefix, parser::kParamPrefix, parser::kOptionalParamPrefix,
                                            parser::kEtaPrefix};
  for (const std::string_view prefix : kPrefixes) {
    if (strings::case_insensitive_starts_with(name, prefix)) {
      return true;
    }
  }
  return false;
}

/// True when `name` is one function-name token: `_xll.<name>()` parses as a
/// single zero-argument call to exactly `_xll.<name>`.
bool IsAddinFunctionName(std::string_view name) {
  if (name.empty()) {
    return false;
  }
  std::string callee(parser::kXllPrefix);
  callee.append(name);
  std::string src = callee;
  src.append("()");
  Arena arena;
  const parser::AstNode* root = parser::parse_strict(src, arena);
  return root != nullptr && root->kind() == parser::NodeKind::Call && root->as_call_arity() == 0U &&
         root->as_call_name() == callee;
}

}  // namespace

/// Decodes the workbook-scope `BrtName` table from `xl/workbook.bin`:
/// ordinary defined names and the hidden `_xlfn.*` / `_xlpm.*`
/// future-function / LET-parameter placeholders `PtgName` resolves by
/// 1-based declaration order. Byte layout verified against a real
/// Excel-365-produced `xl/workbook.bin`:
///   flags (u16) + 3 reserved bytes + itab (i32) + cch (u32) +
///   cch x UTF-16LE code units + <formula body, not consumed here>.
/// Records other than `BrtName` are skipped.
Expected<std::vector<XlsbName>, Error> DecodeWorkbookNames(const std::vector<std::uint8_t>& body) {
  std::vector<XlsbName> names;
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    if (rec.type != static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
      continue;
    }
    ByteSpan p = rec.payload;
    BrtNameHeader header;
    if (!ReadBrtNameHeader(p, header)) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "workbook.bin: BrtName header truncated",
                        kReadXlsbContext);
    }
    ASSIGN_OR_RETURN(auto cch, read_u32(p));
    std::string name;
    if (!read_utf16_units(p, cch, &name)) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb fixed-length wide string truncated",
                        kReadXlsbContext);
    }
    // fBuiltin makes a built-in's English name that built-in (`_xlnm.X`); Excel ignores it on any other text.
    if ((header.flags & kBrtNameFlagBuiltin) != 0U && !IsStoragePlaceholderName(name) &&
        !strings::case_insensitive_starts_with(name, parser::kNamePrefix) && !builtin_name_english(name).empty()) {
      name.insert(0, parser::kNamePrefix);
    }
    XlsbName entry;
    // A scope past INT32_MAX reads as the workbook, as an out-of-range `localSheetId` does.
    entry.itab = header.itab > static_cast<std::uint32_t>(INT32_MAX) ? -1 : static_cast<std::int32_t>(header.itab);
    entry.name = std::move(name);
    entry.hidden = (header.flags & kBrtNameFlagHidden) != 0;
    names.push_back(std::move(entry));
  }
  return names;
}

Expected<std::vector<XlsbSupBook>, Error> DecodeSupBooks(const std::vector<std::uint8_t>& body) {
  std::vector<XlsbSupBook> books;
  ByteSpan cursor{body.data(), body.size()};
  bool inside = false;
  std::size_t active_addin = std::numeric_limits<std::size_t>::max();
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    const auto type = static_cast<XlsbRecordType>(rec.type);
    if (type != XlsbRecordType::BrtSupAddinName) {
      active_addin = std::numeric_limits<std::size_t>::max();
    }
    if (type == XlsbRecordType::BrtBeginExternals) {
      inside = true;
      continue;
    }
    if (type == XlsbRecordType::BrtEndExternals) {
      break;
    }
    if (!inside) {
      continue;
    }
    switch (type) {
      case XlsbRecordType::BrtSupSelf:
        books.push_back(XlsbSupBook{});
        break;
      case XlsbRecordType::BrtSupBookSrc: {
        ByteSpan payload = rec.payload;
        auto rid_or = read_xlwidestring(payload);
        books.push_back(XlsbSupBook{1U, rid_or ? std::move(rid_or.value()) : std::string(), nullptr});
        break;
      }
      case XlsbRecordType::BrtSupAddin: {
        if (rec.payload.size == 0U) {
          auto names = std::make_shared<std::vector<std::string>>();
          books.push_back(XlsbSupBook{0U, std::string(), std::move(names)});
          active_addin = books.size() - 1U;
        } else {
          // A payload-bearing add-in occupies an unresolved external-book slot.
          books.push_back(XlsbSupBook{1U, std::string(), nullptr});
        }
        break;
      }
      case XlsbRecordType::BrtSupSame:
        books.push_back(XlsbSupBook{1U, std::string(), nullptr});
        break;
      case XlsbRecordType::BrtSupAddinName:
        if (active_addin < books.size()) {
          ByteSpan payload = rec.payload;
          auto name_or = read_xlwidestring(payload);
          if (!name_or || payload.size != 0U || !IsAddinFunctionName(name_or.value())) {
            // A malformed name, or one that is not one function name, unresolves the whole book.
            books[active_addin].addin_names.reset();
            books[active_addin].external_book = 1U;
            active_addin = std::numeric_limits<std::size_t>::max();
          } else {
            books[active_addin].addin_names->push_back(std::move(name_or.value()));
          }
        }
        break;
      default:
        // `BrtSupTabs` and the future-record framing that decorates a
        // book entry sit inside the same block without adding a book.
        break;
    }
  }
  // A nameless add-in occupies an unresolved slot. A named add-in does not consume a [N] slot.
  std::uint32_t next_external = 1U;
  for (XlsbSupBook& book : books) {
    if (book.addin_names != nullptr && book.addin_names->empty()) {
      book.addin_names.reset();
      book.external_book = 1U;
    }
    if (book.external_book != 0U) {
      book.external_book = next_external++;
    }
  }
  return books;
}

/// Decodes the `BrtExternSheet` table from `xl/workbook.bin`: resolves a
/// `PtgRef3d` / `PtgArea3d` `ixti` (0-based index into the returned
/// vector) to a `(itabFirst, itabLast)` sheet-index range. Byte layout
/// verified against a real Excel-365-produced `xl/workbook.bin`: u32
/// count, followed by `count` entries of `(iSupBook, itabFirst,
/// itabLast)` as 3 x i32 each. `iSupBook` is resolved through
/// `DecodeSupBooks` so `decode_ptgs` can tell an internal range from an
/// external-workbook one, whose sheet indices index the supporting book
/// rather than this workbook's `sheet_names`.
/// A workbook with no qualified references at all carries no
/// `BrtExternSheet` record, so an empty result is a normal outcome, not
/// an error.
Expected<std::vector<XlsbSheetRange>, Error> DecodeExternSheet(const std::vector<std::uint8_t>& body,
                                                               const std::vector<XlsbSupBook>& books) {
  std::vector<XlsbSheetRange> ranges;
  ByteSpan cursor{body.data(), body.size()};
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    if (rec.type != static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet)) {
      continue;
    }
    ByteSpan p = rec.payload;
    if (p.size < 4U) {
      return read_out_of_range(4U);
    }
    const std::uint32_t count = load_u32(p.data);
    p.data += 4;
    p.size -= 4U;
    // Each entry consumes three u32s. Never reserve beyond what the
    // remaining payload can actually hold, so an attacker-controlled
    // count (up to 4 billion) cannot force a multi-GB reservation before
    // the per-entry reads run out of bytes and fail.
    constexpr std::size_t kExternSheetEntryBytes = 12U;
    const std::size_t reservable =
        static_cast<std::size_t>(std::min<std::uint64_t>(count, p.size / kExternSheetEntryBytes));
    ranges.reserve(reservable);
    for (std::uint32_t i = 0; i < count; ++i) {
      if (p.size < kExternSheetEntryBytes) {
        return read_out_of_range(4U);
      }
      const std::uint32_t sup_book = load_u32(p.data);
      const std::uint32_t first = load_u32(p.data + 4);
      const std::uint32_t last = load_u32(p.data + 8);
      p.data += kExternSheetEntryBytes;
      p.size -= kExternSheetEntryBytes;
      // An `iSupBook` past the end of the list cannot be resolved. Treat
      // it as external: that refuses the reference, where assuming
      // "internal" would bind it to a local sheet by index.
      //
      // An *entirely* absent list is a different situation: the file
      // carries qualified references but no supporting-book block to
      // resolve them against, which no Excel-written file observed here
      // does. Refusing every reference would regress such a file from
      // working to undecodable, so it keeps the weaker rule that index
      // 0 is this workbook.
      std::uint32_t external_book = std::numeric_limits<std::uint32_t>::max();
      std::shared_ptr<const std::vector<std::string>> addin_names;
      if (books.empty()) {
        external_book = sup_book;
      } else if (sup_book < books.size()) {
        if (books[sup_book].addin_names != nullptr) {
          // The nonzero sentinel stays outside [N] so no sheet reference binds here.
          addin_names = books[sup_book].addin_names;
        } else {
          external_book = books[sup_book].external_book;
        }
      }
      XlsbSheetRange range{static_cast<std::int32_t>(first), static_cast<std::int32_t>(last), external_book};
      range.addin_names = std::move(addin_names);
      ranges.push_back(std::move(range));
    }
    break;  // Exactly one BrtExternSheet record per workbook.
  }
  return ranges;
}

/// Registers every user-visible `BrtName` entry as a workbook defined
/// name via a single bulk `Workbook::set_defined_names` call (mirroring
/// the OOXML reader's `ooxml_reader.cpp` pattern -- a load-time
/// population pass, not the incremental single-name edit API
/// `set_defined_name_scoped` guards with dedup/dep-graph-rebuild logic
/// that only matters for post-load mutation). Only the storage
/// placeholders (the `_xlfn.*` / `_xlpm.*` future-function and
/// LET/LAMBDA-parameter names `PtgName` resolves during Ptg decode — see
/// `name_table`) are skipped; they are not user-visible names and never
/// carry a Name Manager comment. A name Excel merely hides from the Name
/// Manager keeps its `fHidden` bit on the produced `DefinedName` and
/// is registered like any other. Walks `xl/workbook.bin`'s `BrtName`
/// records a second time (after `DecodeWorkbookNames` has already built
/// the complete `name_table`), decoding each entry's own formula body so
/// a qualified or name-referencing formula (e.g. `Rate` defined as a
/// cell reference) resolves against the full table rather than a
/// partially-built one. A name whose formula uses a Ptg token outside
/// the supported set logs a structured warning and is skipped rather
/// than failing the whole read — the OOXML reader's `DecodeFormulaText`
/// contract mirrored at the workbook-name level.
Expected<void, Error> RegisterDefinedNames(const std::vector<std::uint8_t>& body,
                                           const std::vector<XlsbName>& name_table,
                                           const std::vector<std::string>& sheet_names,
                                           const std::vector<XlsbSheetRange>& sheet_ranges,
                                           const XlsbExternalBooks& external_books, Workbook& wb,
                                           std::uint32_t* undecoded_defined_name_count,
                                           std::uint32_t* skipped_feature_count) {
  ByteSpan cursor{body.data(), body.size()};
  std::size_t name_index = 0;
  std::vector<DefinedName> out;
  std::vector<Workbook::XlsbPlaceholderMark> placeholder_marks;
  while (cursor.size > 0) {
    ASSIGN_OR_RETURN(auto rec_or, read_record(cursor));
    const XlsbRecord& rec = rec_or;
    if (rec.type != static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
      continue;
    }
    if (name_index >= name_table.size()) {
      break;  // Defensive: should be unreachable (same records, same order).
    }
    const XlsbName& entry = name_table[name_index];
    ++name_index;
    ByteSpan p = rec.payload;
    BrtNameHeader header;
    if (!ReadBrtNameHeader(p, header)) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                        "workbook.bin: BrtName header truncated (defined-name pass)", kReadXlsbContext);
    }
    if (IsStoragePlaceholderName(entry.name)) {
      placeholder_marks.push_back({entry.name, (header.flags & kBrtNameFlagCalcExp) != 0U});
      continue;
    }
    ASSIGN_OR_RETURN(auto cch, read_u32(p));
    // Divide first: `cch * 2` wraps on wasm32.
    if (cch > p.size / 2U) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                        "workbook.bin: BrtName name truncated (defined-name pass)", kReadXlsbContext);
    }
    const std::size_t name_bytes = static_cast<std::size_t>(cch) * 2U;
    p.data += name_bytes;
    p.size -= name_bytes;
    ASSIGN_OR_RETURN(const std::uint32_t cce, read_u32(p));
    ByteSpan rgce;
    if (!take_span(p, cce, &rgce)) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                        "workbook.bin: BrtName formula rgce length exceeds payload", kReadXlsbContext);
    }
    if (cce == 0) {
      // Excel stores an unknown-function callee as an empty BrtName stub so
      // PtgName can index it; it is not a defined name to install on Workbook.
      continue;
    }
    if (entry.name.empty()) {
      // A name without a name cannot be referenced or held, so it is dropped and the load continues.
      StructuredLog("xlsb.defined_name.unnamed_dropped").warn();
      if (skipped_feature_count != nullptr) {
        ++*skipped_feature_count;
      }
      continue;
    }
    // `cb` + `rgcb` ([MS-XLSB] §2.4.649's `CellParsedFormula`): the
    // array-constant / mem-area extra data for this formula's own Ptg
    // tokens. Must be skipped correctly (not just assumed absent) to
    // land on the trailing comment string below.
    ASSIGN_OR_RETURN(const std::uint32_t cb, read_u32(p));
    ByteSpan rgcb;
    if (!take_span(p, cb, &rgcb)) {
      return make_error(FormulonErrorCode::kIoXlsbRecordTruncated,
                        "workbook.bin: BrtName formula rgcb length exceeds payload", kReadXlsbContext);
    }
    Arena arena(kDefaultArenaChunkBytes, kMaxLoadArenaBytes);
    parser::FormulaWhitespace whitespace;
    auto ast_or = decode_ptgs(rgce, rgcb, arena, sheet_names, name_table, sheet_ranges, external_books,
                              /*host_itab=*/-1, std::nullopt, &whitespace, &wb.tables());
    if (!ast_or) {
      StructuredLog("xlsb.defined_name.not_decoded")
          .field("name", entry.name)
          .field("reason", ast_or.error().message())
          .warn();
      if (undecoded_defined_name_count != nullptr) {
        ++*undecoded_defined_name_count;
      }
      continue;
    }
    // Trailing BrtName strings: a plain name carries exactly one, the
    // optional Name Manager comment, as a null `XLNullableWideString`
    // when unset (`read_xlnullablewidestring` maps that to an empty
    // string). This mirrors the writer's `EmitName`.
    ASSIGN_OR_RETURN(auto comment, read_xlnullablewidestring(p));
    // Defined-name formulas store the bare expression text (no leading
    // `=`), matching the OOXML `<definedName>` element's text content.
    DefinedName dn;
    dn.name = entry.name;
    // The decoder names a hidden-name callee with its storage prefix and a
    // book by its link index; the text reads back in formula-bar spelling,
    // like a cell's.
    dn.formula = wb.ingest_stored_formula(parser::format_formula(*ast_or.value(), &whitespace),
                                          Workbook::FormulaSource::kRendered);
    dn.local_sheet_id = entry.itab;
    dn.hidden = entry.hidden;
    dn.comment = std::move(comment);
    dn.function_group = static_cast<std::uint16_t>((header.flags >> kBrtNameGroupShift) & kBrtNameGroupMask);
    if ((header.flags & kBrtNameFlagProc) != 0U) {
      dn.macro_kind = (header.flags & kBrtNameFlagFunc) != 0U ? NameMacroKind::kFunction : NameMacroKind::kCommand;
      dn.macro_future_function = (header.flags & kBrtNameFlagFutureFunction) != 0U;
      // A macro name's four further strings (description, help topic and two unused) are null in Excel's saves.
      bool strings_set = false;
      for (int i = 0; i < 4; ++i) {
        auto text = read_xlnullablewidestring(p);
        strings_set = strings_set || (text && !text.value().empty());
      }
      if (strings_set) {
        StructuredLog("xlsb.defined_name.macro_strings_dropped").field("name", entry.name).warn();
        if (skipped_feature_count != nullptr) {
          ++*skipped_feature_count;
        }
      }
    } else if ((header.flags & kBrtNameFlagFunc) != 0U) {
      // Excel opens a name flagged fFunc without fProc and its save drops the flag.
      StructuredLog("xlsb.defined_name.function_flag_dropped").field("name", entry.name).warn();
      if (skipped_feature_count != nullptr) {
        ++*skipped_feature_count;
      }
    }
    // The `<definedName>` attributes the record holds, in schema order.
    if (dn.macro_kind == NameMacroKind::kNone && dn.function_group != 0U) {
      append_xml_attr_uint(dn.extra_attrs, "functionGroupId", dn.function_group);
    }
    if (header.ch_key >= 0x80U) {
      // A key byte outside ASCII has no single-character `shortcutKey` spelling.
      StructuredLog("xlsb.defined_name.shortcut_key_dropped").field("name", entry.name).warn();
      if (skipped_feature_count != nullptr) {
        ++*skipped_feature_count;
      }
    } else if (header.ch_key != 0U) {
      append_xml_attr_text(dn.extra_attrs, "shortcutKey", std::string(1, static_cast<char>(header.ch_key)));
    }
    if ((header.flags & kBrtNameFlagPublished) != 0U) {
      dn.extra_attrs.append(" publishToServer=\"1\"");
    }
    if ((header.flags & kBrtNameFlagWorkbookParam) != 0U) {
      dn.extra_attrs.append(" workbookParameter=\"1\"");
    }
    out.push_back(std::move(dn));
  }
  wb.set_defined_names(std::move(out));
  wb.set_xlsb_placeholder_marks(std::move(placeholder_marks));
  return Expected<void, Error>::Ok();
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
