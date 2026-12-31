// Implementation of the worksheet print records. See
// `io/xlsb/print_records.h` for the contract.

#include "io/xlsb/print_records.h"

#include <algorithm>
#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/ooxml/print_settings_parse.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/sheet_properties_records.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/resource_budget.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

// BrtPrintOptions bits.
constexpr std::uint32_t kHorizontalCentered = 0x01U;
constexpr std::uint32_t kVerticalCentered = 0x02U;
constexpr std::uint32_t kHeadings = 0x04U;
constexpr std::uint32_t kGridLines = 0x08U;
constexpr std::uint32_t kGridLinesSet = 0x10U;

// BrtPageSetup flag bits, and the values Excel writes for an absent attribute.
constexpr std::uint32_t kOverThenDown = 0x0001U;
constexpr std::uint32_t kLandscape = 0x0002U;
// usePrinterDefaults="0". Excel stores it with a zero paper, scale, dpi and copies and a clear orientation.
constexpr std::uint32_t kNoPrinterDefaults = 0x0004U;
constexpr std::uint32_t kBlackAndWhite = 0x0008U;
constexpr std::uint32_t kDraft = 0x0010U;
constexpr std::uint32_t kCellComments = 0x0020U;
constexpr std::uint32_t kUseFirstPageNumber = 0x0080U;
constexpr std::uint32_t kCommentsAtEnd = 0x0100U;
constexpr unsigned kErrorsShift = 9U;
constexpr unsigned kDefaultScale = 100U;
constexpr unsigned kDefaultDpi = 600U;

// BrtBeginHeaderFooter flag bits.
constexpr std::uint32_t kDifferentOddEven = 0x01U;
constexpr std::uint32_t kDifferentFirst = 0x02U;
constexpr std::uint32_t kScaleWithDoc = 0x04U;
constexpr std::uint32_t kAlignWithMargins = 0x08U;

/// The root element of a raw print fragment; empty when it does not parse.
pugi::xml_node ParseRoot(pugi::xml_document& doc, const std::string& xml, const char* name) {
  if (xml.empty() || !doc.load_buffer(xml.data(), xml.size())) {
    return pugi::xml_node();
  }
  return doc.child(name);
}

std::uint16_t PrintOptionsFlags(const std::string& xml) {
  pugi::xml_document doc;
  const pugi::xml_node node = ParseRoot(doc, xml, "printOptions");
  const auto bit = [&node](const char* name, bool fallback, std::uint32_t mask) {
    return read_xsd_bool(node, name, fallback) ? mask : 0U;
  };
  const std::uint32_t flags = bit("gridLinesSet", true, kGridLinesSet) |
                              bit("horizontalCentered", false, kHorizontalCentered) |
                              bit("verticalCentered", false, kVerticalCentered) | bit("headings", false, kHeadings) |
                              bit("gridLines", false, kGridLines);
  // Five bits, within u16.
  return static_cast<std::uint16_t>(flags);
}

/// The `<printOptions>` stating `flags`, empty when every option is at its
/// default; nullopt for a bit outside the five BrtPrintOptions defines.
std::optional<std::string> PrintOptionsXml(std::uint32_t flags) {
  if ((flags & ~(kGridLinesSet | kHorizontalCentered | kVerticalCentered | kHeadings | kGridLines)) != 0U) {
    return std::nullopt;
  }
  std::string xml;
  for (const auto& [name, mask] : {std::pair<const char*, std::uint32_t>{"horizontalCentered", kHorizontalCentered},
                                   {"verticalCentered", kVerticalCentered},
                                   {"headings", kHeadings},
                                   {"gridLines", kGridLines}}) {
    if ((flags & mask) != 0U) {
      xml.append(" ").append(name).append("=\"1\"");
    }
  }
  if ((flags & kGridLinesSet) == 0U) {
    xml.append(" gridLinesSet=\"0\"");
  }
  return xml.empty() ? std::string() : "<printOptions" + xml + "/>";
}

void EmitMargins(std::vector<std::uint8_t>& dst, const std::string& xml) {
  pugi::xml_document doc;
  const pugi::xml_node node = ParseRoot(doc, xml, "pageMargins");
  const PageMargins defaults;
  std::vector<std::uint8_t> payload;
  for (const ooxml::PageMarginSide& side : ooxml::kPageMarginSides) {
    emit_double(payload, attr_f64(node, side.attr, defaults.*side.member));
  }
  emit_record(dst, kBrtMargins, payload);
}

std::uint32_t ErrorsOrdinal(std::string_view errors) {
  if (errors == "blank") {
    return 1U;
  }
  if (errors == "dash") {
    return 2U;
  }
  if (errors == "NA") {
    return 3U;
  }
  return 0U;
}

void EmitPageSetup(std::vector<std::uint8_t>& dst, const std::string& xml) {
  pugi::xml_document doc;
  const pugi::xml_node node = ParseRoot(doc, xml, "pageSetup");
  const auto bit = [&node](const char* name, std::uint32_t mask) {
    return read_xsd_bool(node, name, false) ? mask : 0U;
  };
  const std::string_view comments = node.attribute("cellComments").value();
  std::uint32_t flags = bit("blackAndWhite", kBlackAndWhite) | bit("draft", kDraft) |
                        bit("useFirstPageNumber", kUseFirstPageNumber) |
                        (ErrorsOrdinal(node.attribute("errors").value()) << kErrorsShift);
  if (std::string_view(node.attribute("pageOrder").value()) == "overThenDown") {
    flags |= kOverThenDown;
  }
  if (std::string_view(node.attribute("orientation").value()) == "landscape") {
    flags |= kLandscape;
  }
  if (comments == "asDisplayed") {
    flags |= kCellComments;
  } else if (comments == "atEnd") {
    flags |= kCellComments | kCommentsAtEnd;
  }
  const std::uint32_t first_page = attr_u32(node, "firstPageNumber", 1U);
  const std::uint32_t fit_width = attr_u32(node, "fitToWidth", 1U);
  const std::uint32_t fit_height = attr_u32(node, "fitToHeight", 1U);
  const bool no_defaults = !read_xsd_bool(node, "usePrinterDefaults", true);
  if (no_defaults) {
    flags &= ~kLandscape;
    if (flags == 0U && first_page == 1U && fit_width == 1U && fit_height == 1U) {
      return;  // Nothing Excel keeps beside it.
    }
    flags |= kNoPrinterDefaults;
  }
  const auto printer_field = [&](const char* name, std::uint32_t fallback) {
    return no_defaults ? 0U : attr_u32(node, name, fallback);
  };
  std::vector<std::uint8_t> payload;
  emit_u32(payload, printer_field("paperSize", ooxml_defaults::kPaperSize));
  emit_u32(payload, printer_field("scale", kDefaultScale));
  emit_u32(payload, printer_field("horizontalDpi", kDefaultDpi));
  emit_u32(payload, printer_field("verticalDpi", kDefaultDpi));
  emit_u32(payload, printer_field("copies", 1U));
  emit_u32(payload, first_page);
  emit_u32(payload, fit_width);
  emit_u32(payload, fit_height);
  // Nine flag bits and the two-bit errors ordinal, within u16.
  emit_u16(payload, static_cast<std::uint16_t>(flags));
  emit_xlnullablewidestring(payload, std::nullopt);
  emit_record(dst, kBrtPageSetup, payload);
}

// Whether BrtPageSetup carries every attribute of `xml`; the printer-settings link is counted on its own.
bool PageSetupWritesAll(const std::string& xml) {
  static constexpr std::array<std::string_view, 16> kCarried = {
      "paperSize",          "scale",         "horizontalDpi", "verticalDpi",        "copies",
      "firstPageNumber",    "fitToWidth",    "fitToHeight",   "useFirstPageNumber", "pageOrder",
      "orientation",        "blackAndWhite", "draft",         "cellComments",       "errors",
      "usePrinterDefaults",
  };
  pugi::xml_document doc;
  const pugi::xml_node node = ParseRoot(doc, xml, "pageSetup");
  for (const pugi::xml_attribute& attr : node.attributes()) {
    const std::string_view name = attr.name();
    const bool link_or_declaration = name == "xmlns" || name.substr(0, 6) == "xmlns:" ||
                                     (name.size() > 3U && name.substr(name.size() - 3U) == ":id");
    if (!link_or_declaration && std::find(kCarried.begin(), kCarried.end(), name) == kCarried.end()) {
      return false;
    }
  }
  return true;
}

/// The BrtPageSetup bits the reader states in `<pageSetup>`; a record carrying another bit stays retained.
constexpr std::uint32_t kDecodedPageSetupFlags = kOverThenDown | kLandscape | kNoPrinterDefaults | kBlackAndWhite |
                                                 kDraft | kCellComments | kUseFirstPageNumber | kCommentsAtEnd |
                                                 (3U << kErrorsShift);
/// Eight u32 fields and the u16 flags, then a null `szRelID` (no printer settings part).
constexpr std::size_t kPageSetupFieldsSize = 34U;
constexpr std::size_t kPageSetupSize = kPageSetupFieldsSize + 4U;
constexpr std::uint32_t kNullStringLength = 0xFFFFFFFFU;

/// The `<pageSetup>` Excel writes in `.xlsx` for a BrtPageSetup, attributes in schema order: values equal to the
/// record's defaults are left out and `orientation` is always stated. `partial` is set
/// for a record holding more than that: a printer-settings relationship, an unmapped flag bit, or comments at the end
/// without the comments bit. Empty for a record that does not parse.
std::string DecodePageSetup(ByteSpan payload, bool& partial) {
  if (payload.size < kPageSetupSize) {
    return std::string();
  }
  const bool linked = load_u32(payload.data + kPageSetupFieldsSize) != kNullStringLength;
  ByteSpan link{payload.data + kPageSetupFieldsSize, payload.size - kPageSetupFieldsSize};
  if (linked ? !read_xlnullablewidestring(link) || link.size != 0U : payload.size != kPageSetupSize) {
    return std::string();
  }
  const std::uint8_t* p = payload.data;
  const std::uint32_t flags = load_u16(p + 32);
  partial = linked || (flags & ~kDecodedPageSetupFlags) != 0U ||
            ((flags & kCommentsAtEnd) != 0U && (flags & kCellComments) == 0U);
  std::string xml = "<pageSetup";
  append_xml_attr_uint_if(xml, "paperSize", load_u32(p), ooxml_defaults::kPaperSize);
  append_xml_attr_uint_if(xml, "scale", load_u32(p + 4U), kDefaultScale);
  append_xml_attr_uint_if(xml, "firstPageNumber", load_u32(p + 20U), 1U);
  append_xml_attr_uint_if(xml, "fitToWidth", load_u32(p + 24U), 1U);
  append_xml_attr_uint_if(xml, "fitToHeight", load_u32(p + 28U), 1U);
  if ((flags & kOverThenDown) != 0U) {
    xml.append(" pageOrder=\"overThenDown\"");
  }
  xml.append((flags & kLandscape) != 0U ? " orientation=\"landscape\"" : " orientation=\"portrait\"");
  if ((flags & kNoPrinterDefaults) != 0U) {
    xml.append(" usePrinterDefaults=\"0\"");
  }
  if ((flags & kBlackAndWhite) != 0U) {
    xml.append(" blackAndWhite=\"1\"");
  }
  if ((flags & kDraft) != 0U) {
    xml.append(" draft=\"1\"");
  }
  if ((flags & kCellComments) != 0U) {
    xml.append((flags & kCommentsAtEnd) != 0U ? " cellComments=\"atEnd\"" : " cellComments=\"asDisplayed\"");
  }
  if ((flags & kUseFirstPageNumber) != 0U) {
    xml.append(" useFirstPageNumber=\"1\"");
  }
  static constexpr std::array<const char*, 4> kErrors = {nullptr, "blank", "dash", "NA"};
  if (const char* errors = kErrors[(flags >> kErrorsShift) & 3U]; errors != nullptr) {
    append_xml_attr(xml, "errors", errors);
  }
  append_xml_attr_uint_if(xml, "horizontalDpi", load_u32(p + 8U), kDefaultDpi);
  append_xml_attr_uint_if(xml, "verticalDpi", load_u32(p + 12U), kDefaultDpi);
  append_xml_attr_uint_if(xml, "copies", load_u32(p + 16U), 1U);
  xml.append("/>");
  return xml;
}

/// BrtMargins: six doubles, left, right, top, bottom, header, footer.
constexpr std::size_t kMarginsSize = 48U;

/// The `<pageMargins>` for a BrtMargins, every side stated as Excel does. A non-finite or negative side takes its
/// default and sets `partial`. Empty for a record of another size.
std::string DecodeMargins(ByteSpan payload, bool& partial) {
  if (payload.size != kMarginsSize) {
    return std::string();
  }
  const PageMargins defaults;
  std::string xml = "<pageMargins";
  for (const ooxml::PageMarginSide& side : ooxml::kPageMarginSides) {
    const double value = load_f64(payload.data);
    payload.data += sizeof(value);
    const bool valid = std::isfinite(value) && value >= 0.0;
    partial = partial || !valid;
    append_xml_attr_number(xml, side.attr, valid ? value : defaults.*side.member);
  }
  xml.append("/>");
  return xml;
}

/// BrtBeginHeaderFooter (flags, then the six strings, an empty one written as null) and its end record.
void EmitHeaderFooter(std::vector<std::uint8_t>& dst, const std::string& xml) {
  pugi::xml_document doc;
  // Keeps all-space sections, which the default parse drops.
  pugi::xml_node node;
  if (!xml.empty() && doc.load_buffer(xml.data(), xml.size(), pugi::parse_default | pugi::parse_ws_pcdata)) {
    node = doc.child("headerFooter");
  }
  const auto bit = [&node](const char* name, bool fallback, std::uint32_t mask) {
    return read_xsd_bool(node, name, fallback) ? mask : 0U;
  };
  const std::uint32_t flags = bit("differentOddEven", false, kDifferentOddEven) |
                              bit("differentFirst", false, kDifferentFirst) | bit("scaleWithDoc", true, kScaleWithDoc) |
                              bit("alignWithMargins", true, kAlignWithMargins);
  std::vector<std::uint8_t> payload;
  // Four bits, within u16.
  emit_u16(payload, static_cast<std::uint16_t>(flags));
  for (const char* part : {"oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"}) {
    const std::string text = text_children(node.child(part));
    emit_xlnullablewidestring(payload, text.empty() ? std::nullopt : std::optional<std::string_view>(text));
  }
  emit_record(dst, kBrtBeginHeaderFooter, payload);
  emit_empty_record(dst, kBrtEndHeaderFooter);
}

/// The manual breaks of one axis between their begin and end records; Excel saves no automatic break.
void EmitBreaks(std::vector<std::uint8_t>& dst, const std::vector<ManualBreak>& breaks, std::uint16_t begin,
                std::uint16_t end) {
  std::uint32_t manual = 0U;
  for (const ManualBreak& brk : breaks) {
    manual += brk.manual ? 1U : 0U;
  }
  if (manual == 0U) {
    return;
  }
  std::vector<std::uint8_t> head;
  emit_u32(head, manual);
  emit_u32(head, manual);
  emit_record(dst, begin, head);
  for (const ManualBreak& brk : breaks) {
    if (!brk.manual) {
      continue;
    }
    std::vector<std::uint8_t> payload;
    emit_u32(payload, brk.id);
    emit_u32(payload, brk.min);
    emit_u32(payload, brk.max);
    emit_u32(payload, 1U);
    emit_u32(payload, brk.pivot ? 1U : 0U);
    emit_record(dst, kBrtBrk, payload);
  }
  emit_empty_record(dst, end);
}

/// The print-record families in stream order.
enum class Family : std::uint8_t { kOptions, kMargins, kPageSetup, kHeaderFooter, kRowBreaks, kColBreaks, kNone };
constexpr std::size_t kFamilyCount = static_cast<std::size_t>(Family::kNone);

/// The family of a retained record; `in_row_breaks` tracks which axis a BrtBrk sits in.
Family FamilyOf(std::uint16_t type, bool& in_row_breaks) {
  switch (type) {
    case kBrtPrintOptions:
      return Family::kOptions;
    case kBrtMargins:
      return Family::kMargins;
    case kBrtPageSetup:
      return Family::kPageSetup;
    case kBrtBeginHeaderFooter:
    case kBrtEndHeaderFooter:
      return Family::kHeaderFooter;
    case kBrtBeginRwBrk:
      in_row_breaks = true;
      return Family::kRowBreaks;
    case kBrtEndRwBrk:
      return Family::kRowBreaks;
    case kBrtBeginColBrk:
      in_row_breaks = false;
      return Family::kColBreaks;
    case kBrtEndColBrk:
      return Family::kColBreaks;
    case kBrtBrk:
      return in_row_breaks ? Family::kRowBreaks : Family::kColBreaks;
    default:
      return Family::kNone;
  }
}

/// True when the model holds `family`, which the writer then emits from it.
bool ModelHolds(Family family, const SheetPrintSettings& print) {
  switch (family) {
    case Family::kOptions:
      return !print.print_options_xml.empty();
    case Family::kMargins:
      return !print.page_margins_xml.empty();
    case Family::kPageSetup:
      return !print.page_setup_xml.empty();
    case Family::kHeaderFooter:
      return !print.header_footer_xml.empty();
    case Family::kRowBreaks:
      return !print.manual_row_breaks.empty();
    case Family::kColBreaks:
      return !print.manual_col_breaks.empty();
    case Family::kNone:
      break;
  }
  return false;
}

void EmitFamily(std::vector<std::uint8_t>& dst, Family family, const SheetPrintSettings& print) {
  switch (family) {
    case Family::kOptions: {
      std::vector<std::uint8_t> options;
      emit_u16(options, PrintOptionsFlags(print.print_options_xml));
      emit_record(dst, kBrtPrintOptions, options);
      break;
    }
    case Family::kMargins:
      EmitMargins(dst, print.page_margins_xml);
      break;
    case Family::kPageSetup:
      EmitPageSetup(dst, print.page_setup_xml);
      break;
    case Family::kHeaderFooter:
      EmitHeaderFooter(dst, print.header_footer_xml);
      break;
    case Family::kRowBreaks:
      EmitBreaks(dst, print.manual_row_breaks, kBrtBeginRwBrk, kBrtEndRwBrk);
      break;
    case Family::kColBreaks:
      EmitBreaks(dst, print.manual_col_breaks, kBrtBeginColBrk, kBrtEndColBrk);
      break;
    case Family::kNone:
      break;
  }
}

/// The retained records of `family`, framed, as the splice keeps them.
std::vector<std::uint8_t> RetainedFamilyBytes(const std::vector<std::uint8_t>& stream,
                                              const std::vector<FramedRecord>& recs, Family family) {
  std::vector<std::uint8_t> out;
  bool in_row_breaks = true;
  for (const FramedRecord& rec : recs) {
    if (FamilyOf(rec.type, in_row_breaks) == family) {
      out.insert(out.end(), stream.begin() + static_cast<std::ptrdiff_t>(rec.begin),
                 stream.begin() + static_cast<std::ptrdiff_t>(rec.end));
    }
  }
  return out;
}

/// The `<headerFooter>` Excel writes in `.xlsx` for a BrtBeginHeaderFooter payload: an attribute only when it differs
/// from its default, the strings in schema order. Empty when the payload does not parse.
std::string DecodeHeaderFooter(ByteSpan payload) {
  if (payload.size < 2U) {
    return std::string();
  }
  const std::uint32_t flags = load_u16(payload.data);
  payload.data += 2U;
  payload.size -= 2U;
  pugi::xml_document doc;
  pugi::xml_node root = doc.append_child("headerFooter");
  if ((flags & kDifferentOddEven) != 0U) {
    root.append_attribute("differentOddEven") = "1";
  }
  if ((flags & kDifferentFirst) != 0U) {
    root.append_attribute("differentFirst") = "1";
  }
  if ((flags & kScaleWithDoc) == 0U) {
    root.append_attribute("scaleWithDoc") = "0";
  }
  if ((flags & kAlignWithMargins) == 0U) {
    root.append_attribute("alignWithMargins") = "0";
  }
  for (const char* part : {"oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"}) {
    auto text = read_xlnullablewidestring(payload);
    if (!text) {
      return std::string();
    }
    if (!text.value().empty()) {
      root.append_child(part).text().set(text.value().c_str());
    }
  }
  return raw_xml(root);
}

/// Sets `print.header_footer_xml` when the record set re-encodes to exactly the retained bytes.
void DecodeHeaderFooterFamily(const std::vector<std::uint8_t>& stream, const std::vector<FramedRecord>& recs,
                              SheetPrintSettings& print) {
  for (const FramedRecord& rec : recs) {
    if (rec.type != kBrtBeginHeaderFooter) {
      continue;
    }
    std::string xml = DecodeHeaderFooter(rec.payload);
    std::vector<std::uint8_t> again;
    EmitHeaderFooter(again, xml);
    if (!xml.empty() && again == RetainedFamilyBytes(stream, recs, Family::kHeaderFooter)) {
      print.header_footer_xml = std::move(xml);
    }
    return;
  }
}

/// BrtBrk: id, min, max, then the manual and page-break flags.
constexpr std::size_t kBreakSize = 20U;

using PartialFamilies = std::array<bool, kFamilyCount>;

/// Sets the break vectors to every break the retained records state, normalized as the xlsx reader leaves them. An
/// axis is partial when the writer would not emit its records from them: an automatic break, more breaks than the
/// model holds, or a record it would write differently.
void DecodeBreakFamilies(const std::vector<std::uint8_t>& stream, const std::vector<FramedRecord>& recs,
                         SheetPrintSettings& print, PartialFamilies& partial,
                         std::array<std::uint32_t, kFamilyCount>& dropped) {
  std::vector<ManualBreak>* axis = nullptr;
  for (const FramedRecord& rec : recs) {
    if (rec.type == kBrtBeginRwBrk || rec.type == kBrtBeginColBrk) {
      axis = rec.type == kBrtBeginRwBrk ? &print.manual_row_breaks : &print.manual_col_breaks;
    } else if (rec.type == kBrtEndRwBrk || rec.type == kBrtEndColBrk) {
      axis = nullptr;
    } else if (rec.type == kBrtBrk && axis != nullptr && rec.payload.size == kBreakSize) {
      const std::uint8_t* p = rec.payload.data;
      axis->push_back(ManualBreak{load_u32(p), load_u32(p + 4U), load_u32(p + 8U), load_u32(p + 12U) == 1U,
                                  load_u32(p + 16U) == 1U});
    }
  }
  const auto finish = [&](std::vector<ManualBreak>& found, Family family, std::uint16_t begin, std::uint16_t end) {
    if (found.empty()) {
      return;
    }
    // Checked in stored order against the retained bytes, then sorted.
    std::vector<std::uint8_t> again;
    EmitBreaks(again, found, begin, end);
    partial[static_cast<std::size_t>(family)] =
        found.size() > kMaxManualBreaksPerAxis || again != RetainedFamilyBytes(stream, recs, family);
    const std::size_t stated = found.size();
    ooxml::normalize_manual_breaks(found);
    dropped[static_cast<std::size_t>(family)] = static_cast<std::uint32_t>(stated - found.size());
  };
  finish(print.manual_row_breaks, Family::kRowBreaks, kBrtBeginRwBrk, kBrtEndRwBrk);
  finish(print.manual_col_breaks, Family::kColBreaks, kBrtBeginColBrk, kBrtEndColBrk);
}

/// What the retained records state, and the families whose records hold more than that.
struct RetainedPrint {
  SheetPrintSettings print;
  PartialFamilies partial{};
  /// Per break family, the repeated and over-limit breaks the read left out.
  std::array<std::uint32_t, kFamilyCount> dropped{};
};

RetainedPrint DecodeRetained(const std::vector<std::uint8_t>& stream, const std::vector<FramedRecord>& recs) {
  RetainedPrint out;
  SheetPrintSettings& print = out.print;
  for (const FramedRecord& rec : recs) {
    if (rec.type == kBrtPageSetup && print.page_setup_xml.empty()) {
      print.page_setup_xml = DecodePageSetup(rec.payload, out.partial[static_cast<std::size_t>(Family::kPageSetup)]);
    } else if (rec.type == kBrtMargins && print.page_margins_xml.empty()) {
      print.page_margins_xml = DecodeMargins(rec.payload, out.partial[static_cast<std::size_t>(Family::kMargins)]);
    } else if (rec.type == kBrtPrintOptions && print.print_options_xml.empty()) {
      // Adopted only when the writer re-emits exactly the retained payload.
      std::optional<std::string> xml =
          rec.payload.size == 2U ? PrintOptionsXml(load_u16(rec.payload.data)) : std::nullopt;
      if (xml && !xml->empty() && load_u16(rec.payload.data) == PrintOptionsFlags(*xml)) {
        print.print_options_xml = std::move(*xml);
      }
    }
  }
  DecodeHeaderFooterFamily(stream, recs, print);
  DecodeBreakFamilies(stream, recs, print, out.partial, out.dropped);
  return out;
}

bool SameBreaks(const std::vector<ManualBreak>& lhs, const std::vector<ManualBreak>& rhs) {
  return std::equal(lhs.begin(), lhs.end(), rhs.begin(), rhs.end(), [](const ManualBreak& a, const ManualBreak& b) {
    return a.id == b.id && a.min == b.min && a.max == b.max && a.manual == b.manual && a.pivot == b.pivot;
  });
}

/// True when `family` of the model is still what was read from records holding more, which are then written back.
bool KeepsRetained(Family family, const RetainedPrint& retained, const SheetPrintSettings& print) {
  if (!retained.partial[static_cast<std::size_t>(family)]) {
    return false;
  }
  switch (family) {
    case Family::kMargins:
      return print.page_margins_xml == retained.print.page_margins_xml;
    case Family::kPageSetup:
      return print.page_setup_xml == retained.print.page_setup_xml;
    case Family::kRowBreaks:
      return SameBreaks(print.manual_row_breaks, retained.print.manual_row_breaks);
    case Family::kColBreaks:
      return SameBreaks(print.manual_col_breaks, retained.print.manual_col_breaks);
    default:
      return false;
  }
}

}  // namespace

bool model_owns_print_records(const SheetPrintSettings& print) {
  for (std::size_t i = 0; i < kFamilyCount; ++i) {
    if (ModelHolds(static_cast<Family>(i), print)) {
      return true;
    }
  }
  return false;
}

std::uint32_t decode_print_records(const std::vector<std::uint8_t>& after_hyperlinks, SheetPrintSettings& print) {
  RetainedPrint file = DecodeRetained(after_hyperlinks, split_records(after_hyperlinks));
  SheetPrintSettings& read = file.print;
  const auto adopt = [](auto& model, auto& found) {
    if (!model.empty() || found.empty()) {
      return false;
    }
    model = std::move(found);
    return true;
  };
  if (adopt(print.page_setup_xml, read.page_setup_xml)) {
    ooxml::refresh_structured_views("pageSetup", print.page_setup_xml, print);
  }
  if (adopt(print.page_margins_xml, read.page_margins_xml)) {
    ooxml::refresh_structured_views("pageMargins", print.page_margins_xml, print);
  }
  adopt(print.print_options_xml, read.print_options_xml);
  adopt(print.header_footer_xml, read.header_footer_xml);
  std::uint32_t dropped = 0;
  if (adopt(print.manual_row_breaks, read.manual_row_breaks)) {
    dropped += file.dropped[static_cast<std::size_t>(Family::kRowBreaks)];
  }
  if (adopt(print.manual_col_breaks, read.manual_col_breaks)) {
    dropped += file.dropped[static_cast<std::size_t>(Family::kColBreaks)];
  }
  return dropped;
}

std::uint32_t replaced_print_families(const std::vector<std::uint8_t>& after_hyperlinks,
                                      const SheetPrintSettings& print) {
  const std::vector<FramedRecord> recs = split_records(after_hyperlinks);
  const RetainedPrint file = DecodeRetained(after_hyperlinks, recs);
  std::uint32_t count = 0;
  for (std::size_t i = 0; i < kFamilyCount; ++i) {
    const auto family = static_cast<Family>(i);
    count += file.partial[i] && ModelHolds(family, print) && !KeepsRetained(family, file, print) ? 1U : 0U;
  }
  return count;
}

std::optional<std::string> decode_print_options(ByteSpan payload) {
  if (payload.size != 2U) {
    return std::nullopt;
  }
  const std::uint32_t flags = load_u16(payload.data);
  if ((flags & kGridLinesSet) == 0U) {
    return std::nullopt;
  }
  return PrintOptionsXml(flags);
}

std::uint32_t unwritten_print_families(const std::vector<std::uint8_t>& after_hyperlinks,
                                       const SheetPrintSettings& print) {
  std::array<bool, kFamilyCount> retained{};
  bool in_row_breaks = true;
  const std::vector<FramedRecord> recs = split_records(after_hyperlinks);
  const PartialFamilies partial = DecodeRetained(after_hyperlinks, recs).partial;
  for (const FramedRecord& rec : recs) {
    const Family family = FamilyOf(rec.type, in_row_breaks);
    if (family == Family::kNone) {
      continue;
    }
    // Print options all at their defaults state nothing the model could miss.
    if (family == Family::kOptions) {
      const std::optional<std::string> xml = decode_print_options(rec.payload);
      if (xml && xml->empty()) {
        continue;
      }
    }
    retained[static_cast<std::size_t>(family)] = true;
  }
  std::uint32_t count = 0;
  for (std::size_t i = 0; i < kFamilyCount; ++i) {
    count += retained[i] && (partial[i] || !ModelHolds(static_cast<Family>(i), print)) ? 1U : 0U;
  }
  return count;
}

void emit_view_print_records(std::vector<std::uint8_t>& dst, const SheetPrintSettings& print) {
  for (const Family family : {Family::kRowBreaks, Family::kColBreaks, Family::kMargins, Family::kOptions,
                              Family::kPageSetup, Family::kHeaderFooter}) {
    if (ModelHolds(family, print) || family == Family::kOptions) {
      EmitFamily(dst, family, print);
    }
  }
}

void emit_chartsheet_print_records(std::vector<std::uint8_t>& dst, const SheetPrintSettings& print) {
  for (const Family family : {Family::kMargins, Family::kHeaderFooter}) {
    if (ModelHolds(family, print)) {
      EmitFamily(dst, family, print);
    }
  }
}

void drop_modelled_print_records(std::vector<std::uint8_t>& after_hyperlinks, const SheetPrintSettings& print) {
  const std::vector<FramedRecord> recs = split_records(after_hyperlinks);
  if (recs.empty()) {
    return;
  }
  const PartialFamilies partial = DecodeRetained(after_hyperlinks, recs).partial;
  std::vector<std::uint8_t> kept;
  bool in_row_breaks = true;
  for (const FramedRecord& rec : recs) {
    const Family family = FamilyOf(rec.type, in_row_breaks);
    if (family == Family::kNone || !ModelHolds(family, print) || partial[static_cast<std::size_t>(family)]) {
      kept.insert(kept.end(), after_hyperlinks.begin() + static_cast<std::ptrdiff_t>(rec.begin),
                  after_hyperlinks.begin() + static_cast<std::ptrdiff_t>(rec.end));
    }
  }
  after_hyperlinks = std::move(kept);
}

bool has_deferred_print_settings(const SheetPrintSettings& print) {
  // The xlsb save writes no printer-settings part, so a sheet linking one loses it, nor a paper stated by its size.
  return !sheet_pr_writes_all(print.sheet_pr_xml) || !PageSetupWritesAll(print.page_setup_xml) ||
         !print.printer_settings_rid.empty();
}

void splice_print_records(std::vector<std::uint8_t>& after_hyperlinks, const SheetPrintSettings& print) {
  const std::vector<FramedRecord> recs = split_records(after_hyperlinks);
  if (!after_hyperlinks.empty() && recs.empty()) {
    return;
  }
  const RetainedPrint file = DecodeRetained(after_hyperlinks, recs);
  if (!model_owns_print_records(print) &&
      std::none_of(file.partial.begin(), file.partial.end(), [](bool partial) { return partial; })) {
    return;
  }
  std::array<std::vector<std::uint8_t>, kFamilyCount> retained;
  std::vector<std::uint8_t> rest;
  bool in_row_breaks = true;
  for (const FramedRecord& rec : recs) {
    const Family family = FamilyOf(rec.type, in_row_breaks);
    std::vector<std::uint8_t>& slot = family == Family::kNone ? rest : retained[static_cast<std::size_t>(family)];
    slot.insert(slot.end(), after_hyperlinks.begin() + static_cast<std::ptrdiff_t>(rec.begin),
                after_hyperlinks.begin() + static_cast<std::ptrdiff_t>(rec.end));
  }
  std::vector<std::uint8_t> out;
  for (std::size_t i = 0; i < kFamilyCount; ++i) {
    const auto family = static_cast<Family>(i);
    // Every sheet carries BrtPrintOptions, so one neither stated nor retained is written with the defaults.
    const bool keep = KeepsRetained(family, file, print);
    if (!keep && (ModelHolds(family, print) || (family == Family::kOptions && retained[i].empty()))) {
      EmitFamily(out, family, print);
    } else if (keep || !file.partial[i]) {
      // A partial family the model no longer holds was cleared from it.
      out.insert(out.end(), retained[i].begin(), retained[i].end());
    }
  }
  out.insert(out.end(), rest.begin(), rest.end());
  after_hyperlinks = std::move(out);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
