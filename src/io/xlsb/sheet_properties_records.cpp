#include "io/xlsb/sheet_properties_records.h"

#include <algorithm>
#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <string>
#include <string_view>
#include <utility>

#include "color_resolve.h"
#include "io/ooxml_defs.h"
#include "io/sheet_phonetic.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/brt_color.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/guid_text.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "sheet_layout.h"
#include "sheet_passthrough.h"
#include "utils/a1_ref.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/number_text.h"
#include "utils/status_macros.h"
#include "utils/xsd_bool.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// The `BrtWsProp` fields `emit_ws_prop`
/// writes for a sheet with no source record of its own. A source record
/// matching them carries nothing beyond what the writer will re-derive;
/// one that differs carries flags (the dialog-sheet bit, reserved bits) the
/// model has no field for.
constexpr std::uint16_t kDefaultWsPropFlags = 0x04C9U;
constexpr std::uint8_t kDefaultWsPropFlags2 = 0x02U;
// flags2 bit 0: the sheet AutoFilter has a criterion (`filterMode`).
constexpr std::uint8_t kWsPropFilterMode = 0x01U;
constexpr std::uint32_t kWsPropSyncUnused = 0xFFFFFFFFU;

/// A boolean `<sheetPr>` member and the BrtWsProp flag bit Excel saves it in.
struct SheetPrFlag {
  const char* element;
  const char* attribute;
  std::uint16_t bit;
  bool default_value;
};

/// Every boolean `<sheetPr>` member BrtWsProp carries, in the order Excel writes
/// them in `.xlsx` (`syncRef` follows `syncVertical`). Their defaults make up
/// `kDefaultWsPropFlags`.
constexpr SheetPrFlag kSheetPrFlags[] = {
    {"sheetPr", "syncHorizontal", 0x1000U, false},
    {"sheetPr", "syncVertical", 0x2000U, false},
    {"sheetPr", "transitionEvaluation", 0x4000U, false},
    {"sheetPr", "transitionEntry", 0x8000U, false},
    {"sheetPr", "published", 0x0008U, true},
    {"outlinePr", "applyStyles", 0x0020U, false},
    {"outlinePr", "summaryBelow", 0x0040U, true},
    {"outlinePr", "summaryRight", 0x0080U, true},
    {"outlinePr", "showOutlineSymbols", 0x0400U, true},
    {"pageSetUpPr", "autoPageBreaks", 0x0001U, true},
    {"pageSetUpPr", "fitToPage", 0x0100U, false},
};
constexpr std::uint16_t kWsPropFitToPage = 0x0100U;

constexpr std::uint16_t SheetPrFlagBits() {
  std::uint16_t bits = 0;
  for (const SheetPrFlag& flag : kSheetPrFlags) {
    bits = static_cast<std::uint16_t>(bits | flag.bit);
  }
  return bits;
}

/// The `<sheetPr>` members BrtWsProp writes from the model; any other member or value is reported as deferred.
bool IsWrittenSheetPrAttribute(std::string_view element, const pugi::xml_attribute& attr) {
  const std::string_view name = attr.name();
  if (is_namespace_declaration(name)) {
    return true;
  }
  for (const SheetPrFlag& flag : kSheetPrFlags) {
    if (element == flag.element && name == flag.attribute) {
      return true;
    }
  }
  if (element == "sheetPr") {
    // filterMode is derived from the AutoFilter rather than read from the attribute; Excel drops
    // enableFormatConditionsCalculation when it opens a file and always saves the flag set.
    return name == "codeName" || name == "filterMode" || name == "syncRef" ||
           name == "enableFormatConditionsCalculation";
  }
  return element == "tabColor";
}

/// BrtWsFmtInfo: the dxGCol sentinel for "no default column width" and the
/// row height Excel writes when no default is set.
constexpr std::uint32_t kAbsentDefaultColumnWidth = 0xFFFFFFFFU;
constexpr std::uint16_t kCanonicalDefaultRowHeightTwips = 300U;
/// cchDefColWidth written for a base column width Excel does not hold.
constexpr std::uint16_t kStandInBaseColumnWidth = 8U;
/// dxGCol counts 1/256 characters; miyDefRwHeight counts twips.
constexpr double kColumnWidthUnits = 256.0;
/// Excel clamps a larger miyDefRwHeight to 8190 twips (409.5 pt) when it opens an xlsb.
constexpr std::uint16_t kXlsbMaxDefaultRowHeightTwips = 8190U;
/// BrtWsFmtInfo flag bits: fUnsynced, fDyZero, fExAsc, fExDsc, then reserved bits up to the outline bytes.
constexpr std::uint32_t kWsFmtUnsynced = 0x00000001U;
constexpr std::uint32_t kWsFmtDyZero = 0x00000002U;
constexpr std::uint32_t kWsFmtExAsc = 0x00000004U;
constexpr std::uint32_t kWsFmtExDsc = 0x00000008U;
constexpr std::uint32_t kWsFmtReservedFlags = 0x0000FFF0U;

/// Appends `<tabColor .../>` for the decoded `BrtColor`, or nothing when
/// the colour is automatic -- Excel writes no `<tabColor>` for the
/// default tab, and an explicit `auto="1"` would make the two containers
/// disagree on an otherwise identical sheet.
void AppendTabColor(std::string& out, const ColorSpec& spec, std::uint32_t argb) {
  char buf[16];
  switch (spec.kind) {
    case ColorSpec::Kind::kRgb:
      format_hex(buf, sizeof(buf), argb, 8, true);
      out.append("<tabColor rgb=\"").append(buf).append("\"/>");
      break;
    case ColorSpec::Kind::kTheme:
      format_unsigned(buf, sizeof(buf), spec.theme);
      out.append("<tabColor theme=\"").append(buf).push_back('"');
      if (spec.tint != 0.0) {
        // Shortest round-trip spelling, matching the styles writer: the
        // same tint must not be spelled two ways depending on whether the
        // sheet came in as XLSB or XLSX.
        append_xml_attr_number(out, "tint", spec.tint);
      }
      out.append("/>");
      break;
    case ColorSpec::Kind::kIndexed:
      format_unsigned(buf, sizeof(buf), spec.indexed);
      out.append("<tabColor indexed=\"").append(buf).append("\"/>");
      break;
    case ColorSpec::Kind::kAuto:
    case ColorSpec::Kind::kNone:
      break;
  }
}

/// The `<sheetPr>` members `BrtWsProp` carries besides the tab colour, in
/// the wire form the record wants them.
struct WorksheetProperties {
  std::uint16_t flags = kDefaultWsPropFlags;
  /// The 0-based `syncRef` cell; `kWsPropSyncUnused` when the sheet states none.
  std::uint32_t sync_row = kWsPropSyncUnused;
  std::uint32_t sync_col = kWsPropSyncUnused;
  std::string code_name;
  /// `filterMode`, which only a sheet whose AutoFilter stays outside the model relies on.
  bool filter_mode = false;
};

/// Reads the code name back out of the sheet's retained `<sheetPr>` fragment,
/// the inverse of `decode_ws_prop`. The tab colour comes from the typed field.
///
/// Each boolean member of `kSheetPrFlags` sets or clears its flag bit, and
/// `syncRef` becomes the sync cell. Members the record does not write
/// (`sheet_pr_writes_all`) stay in the fragment and reach an `.xlsx` save
/// unchanged.
WorksheetProperties ParseSheetProperties(std::string_view raw) {
  WorksheetProperties out;
  if (raw.empty()) {
    return out;
  }
  pugi::xml_document doc;
  if (!doc.load_buffer(raw.data(), raw.size())) {
    return out;
  }
  const pugi::xml_node sheet_pr = doc.document_element();
  if (!sheet_pr || std::string_view(sheet_pr.name()) != "sheetPr") {
    return out;
  }
  out.code_name = sheet_pr.attribute("codeName").value();
  out.filter_mode = read_xsd_bool(sheet_pr, "filterMode", false);
  out.flags = 0;
  for (const SheetPrFlag& flag : kSheetPrFlags) {
    const pugi::xml_node node = std::string_view(flag.element) == "sheetPr" ? sheet_pr : sheet_pr.child(flag.element);
    if (read_xsd_bool(node, flag.attribute, flag.default_value)) {
      out.flags = static_cast<std::uint16_t>(out.flags | flag.bit);
    }
  }
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  if (a1::parse_a1_ref(sheet_pr.attribute("syncRef").value(), &row, &col)) {
    out.sync_row = row;
    out.sync_col = col;
  }
  return out;
}

}  // namespace

bool sheet_pr_writes_all(std::string_view raw) {
  if (raw.empty()) {
    return true;
  }
  pugi::xml_document doc;
  if (!doc.load_buffer(raw.data(), raw.size())) {
    return false;
  }
  const pugi::xml_node sheet_pr = doc.document_element();
  if (std::string_view(sheet_pr.name()) != "sheetPr") {
    return false;
  }
  for (const pugi::xml_attribute& attr : sheet_pr.attributes()) {
    if (!IsWrittenSheetPrAttribute("sheetPr", attr)) {
      return false;
    }
  }
  for (const pugi::xml_node& child : sheet_pr.children()) {
    const std::string_view element = child.name();
    if (element != "outlinePr" && element != "pageSetUpPr" && element != "tabColor") {
      return false;
    }
    for (const pugi::xml_attribute& attr : child.attributes()) {
      if (!IsWrittenSheetPrAttribute(element, attr)) {
        return false;
      }
    }
  }
  return true;
}

/// Decodes `BrtWsProp` ([MS-XLSB] §2.4.858) into the sheet's raw
/// `<sheetPr>` fragment. Layout, verified against a real
/// Excel-365-produced `xl/worksheets/sheetN.bin` and symmetric with
/// `emit_ws_prop`: three flag bytes, an 8-byte `BrtColor` tab colour,
/// `rwSync` and `colSync`, then the VBA `CodeName` as an XLWideString.
///
/// The record reaches the model as XML rather than as typed fields
/// because `<sheetPr>` is what `SheetPrintSettings` stores and what the
/// introspection API hands back: routing the XLSB form through the same
/// string makes a `.xlsb`-loaded sheet answer exactly as its `.xlsx` twin
/// does. The outline flags and fitToPage become `<outlinePr>` and
/// `<pageSetUpPr>` as Excel writes them in `.xlsx`. A sheet with none of
/// these and no code name, filter mode or tab colour produces no fragment
/// at all, which is also what the OOXML reader records for a worksheet with
/// no `<sheetPr>` element.
///
/// Returns `false` when the record carried flag or sync fields the model
/// has no room for, so the caller can report the residue.
Expected<bool, Error> decode_ws_prop(const XlsbRecord& rec, Sheet& sheet, std::size_t sheet_index) {
  ByteSpan p = rec.payload;
  auto flags_or = read_u16(p);
  auto flags2_or = read_u8(p);
  auto color_flags_or = read_u8(p);
  auto color_index_or = read_u8(p);
  auto color_tint_or = read_u16(p);
  auto red_or = read_u8(p);
  auto green_or = read_u8(p);
  auto blue_or = read_u8(p);
  auto alpha_or = read_u8(p);
  auto rw_sync_or = read_u32(p);
  auto col_sync_or = read_u32(p);
  if (!flags_or || !flags2_or || !color_flags_or || !color_index_or || !color_tint_or || !red_or || !green_or ||
      !blue_or || !alpha_or || !rw_sync_or || !col_sync_or) {
    return make_error(FormulonErrorCode::kIoXlsbRecordTruncated, "xlsb BrtWsProp fields truncated",
                      "context=xlsb_reader sheet_index=" + std::to_string(sheet_index));
  }
  ASSIGN_OR_RETURN(const std::string code_name, read_xlwidestring(p));

  const std::uint32_t argb = pack_argb(alpha_or.value(), red_or.value(), green_or.value(), blue_or.value());
  ColorSpec tab;
  if (!decode_brt_color_selector(static_cast<std::uint8_t>(color_flags_or.value() >> 1U), color_index_or.value(),
                                 color_tint_or.value(), argb, tab)) {
    tab.kind = ColorSpec::Kind::kAuto;
  }
  // Excel marks the default tab with the automatic palette slot rather
  // than the automatic colour type, so both spellings mean "no tab
  // colour" and neither produces a `<tabColor>` element.
  if (tab.kind == ColorSpec::Kind::kIndexed && color_index_or.value() == kBrtColorAutoIndex) {
    tab.kind = ColorSpec::Kind::kAuto;
  }

  std::string sheet_pr;
  std::string body;
  AppendTabColor(body, tab, argb);
  const bool has_tab_color = !body.empty();
  const std::uint16_t flags = flags_or.value();
  // Each member away from its default, spelled as Excel writes it in `.xlsx`.
  std::string sheet_attrs;
  std::string_view open_child;
  const auto close_child = [&] {
    if (!open_child.empty()) {
      body.append("/>");
    }
    open_child = {};
  };
  for (const SheetPrFlag& flag : kSheetPrFlags) {
    const bool value = (flags & flag.bit) != 0U;
    if (value != flag.default_value) {
      const bool on_root = std::string_view(flag.element) == "sheetPr";
      if (!on_root && open_child != flag.element) {
        close_child();
        open_child = flag.element;
        body.append("<").append(open_child);
      }
      std::string& out = on_root ? sheet_attrs : body;
      out.append(" ").append(flag.attribute).append(value ? "=\"1\"" : "=\"0\"");
    }
    if (std::string_view(flag.attribute) == "syncVertical" && rw_sync_or.value() != kWsPropSyncUnused &&
        col_sync_or.value() != kWsPropSyncUnused) {
      std::string ref;
      if (a1::append_a1(ref, rw_sync_or.value(), col_sync_or.value())) {
        append_xml_attr(sheet_attrs, "syncRef", ref);
      }
    }
  }
  close_child();
  const bool filter_mode = (flags2_or.value() & kWsPropFilterMode) != 0U;
  if (!sheet_attrs.empty() || !code_name.empty() || filter_mode || !body.empty()) {
    sheet_pr.append("<sheetPr");
    sheet_pr.append(sheet_attrs);
    if (!code_name.empty()) {
      append_xml_attr(sheet_pr, "codeName", code_name);
    }
    if (filter_mode) {
      sheet_pr.append(" filterMode=\"1\"");
    }
    if (body.empty()) {
      sheet_pr.append("/>");
    } else {
      sheet_pr.push_back('>');
      sheet_pr.append(body);
      sheet_pr.append("</sheetPr>");
    }
  }
  if (!sheet_pr.empty()) {
    SheetPrintSettings& print = sheet.mutable_print_settings();
    print.sheet_pr_xml = std::move(sheet_pr);
    print.page_setup.fit_to_page = (flags & kWsPropFitToPage) != 0U;
    // The automatic tab emits no `<tabColor>`, so the typed field is absent too.
    print.tab_color = has_tab_color ? tab : ColorSpec{};
    if (print.tab_color.kind == ColorSpec::Kind::kRgb) {
      print.tab_color.rgb = argb;
    }
  }

  constexpr std::uint16_t kDecodedFlags = SheetPrFlagBits();
  return (flags & ~kDecodedFlags) == (kDefaultWsPropFlags & ~kDecodedFlags) &&
         (flags2_or.value() & ~kWsPropFilterMode) == kDefaultWsPropFlags2;
}

std::array<std::uint8_t, 8> encode_tab_color(const ColorSpec& spec, const Theme& theme) {
  switch (spec.kind) {
    case ColorSpec::Kind::kRgb:
      return encode_brt_color(spec.rgb, spec);
    case ColorSpec::Kind::kTheme:
    case ColorSpec::Kind::kIndexed:
      return encode_brt_color(
          resolve_color(spec, theme, ThemeSource::kPart, IndexedPalette{}, ColorContext::kFillForeground).argb, spec);
    case ColorSpec::Kind::kAuto:
    case ColorSpec::Kind::kNone:
      break;
  }
  return {0U, kBrtColorAutoIndex, 0U, 0U, 0U, 0U, 0U, 0U};
}

/// Emits the worksheet-properties record which starts the mandatory worksheet
/// prefix. `BrtWsDim` must follow this record before the view collection.
void emit_ws_prop(std::vector<std::uint8_t>& dst, const Sheet& sheet, const Theme& theme) {
  const WorksheetProperties properties_model = ParseSheetProperties(sheet.print_settings().sheet_pr_xml);
  std::vector<std::uint8_t> properties;
  emit_u16(properties, properties_model.flags);
  // A modelled AutoFilter decides the filter mode; a retained one keeps what the source stated.
  const AutoFilter* filter = sheet.auto_filter();
  const bool filter_mode = filter != nullptr ? auto_filter_block_has_criteria(*filter) : properties_model.filter_mode;
  // Evaluate conditional formatting, and the filter mode the AutoFilter implies.
  emit_u8(properties, static_cast<std::uint8_t>(kDefaultWsPropFlags2 | (filter_mode ? kWsPropFilterMode : 0U)));
  const std::array<std::uint8_t, 8> tab = encode_tab_color(sheet.print_settings().tab_color, theme);
  properties.insert(properties.end(), tab.begin(), tab.end());
  emit_u32(properties, properties_model.sync_row);  // rwSync
  emit_u32(properties, properties_model.sync_col);  // colSync
  emit_xlwidestring(properties, properties_model.code_name);
  emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp), properties);
}

/// Decodes the fixed-width worksheet default-format record into the sheet's
/// `<sheetFormatPr>` model.
bool decode_ws_fmt_info(const XlsbRecord& rec, Sheet& sheet) {
  ByteSpan p = rec.payload;
  auto dx_g_col_or = read_u32(p);
  auto cch_def_col_width_or = read_u16(p);
  auto miy_def_rw_height_or = read_u16(p);
  auto flags_or = read_u32(p);
  if (!dx_g_col_or || !cch_def_col_width_or || !miy_def_rw_height_or || !flags_or) {
    return false;
  }
  const std::uint32_t dx_g_col = dx_g_col_or.value();
  const std::uint16_t cch_def_col_width = cch_def_col_width_or.value();
  const std::uint32_t flags = flags_or.value();
  const std::uint8_t row_outline_max = static_cast<std::uint8_t>((flags >> 16U) & 0xFFU);
  const std::uint8_t col_outline_max = static_cast<std::uint8_t>((flags >> 24U) & 0xFFU);
  const bool width_valid = dx_g_col == kAbsentDefaultColumnWidth ||
                           IsValidDefaultColWidth(static_cast<double>(dx_g_col) / kColumnWidthUnits);
  if (!width_valid || !IsValidBaseColWidth(static_cast<double>(cch_def_col_width)) ||
      (flags & kWsFmtReservedFlags) != 0U || row_outline_max > kMaxOutlineLevel || col_outline_max > kMaxOutlineLevel) {
    return false;
  }

  SheetFormatDefaults& defaults = sheet.mutable_format_defaults();
  defaults.base_col_width = static_cast<double>(cch_def_col_width);
  if (dx_g_col == kAbsentDefaultColumnWidth) {
    defaults.has_default_col_width = false;
    defaults.default_col_width = 0.0;
  } else {
    defaults.has_default_col_width = true;
    defaults.default_col_width = static_cast<double>(dx_g_col) / kColumnWidthUnits;
  }
  // Excel always writes miyDefRwHeight, so the record carries the default
  // row height whether or not fUnsynced marks it as a custom override.
  defaults.has_default_row_height = true;
  defaults.default_row_height =
      static_cast<double>(std::min(miy_def_rw_height_or.value(), kXlsbMaxDefaultRowHeightTwips)) / kTwipsPerPoint;
  defaults.custom_height = (flags & kWsFmtUnsynced) != 0U;
  defaults.zero_height = (flags & kWsFmtDyZero) != 0U;
  defaults.thick_top = (flags & kWsFmtExAsc) != 0U;
  defaults.thick_bottom = (flags & kWsFmtExDsc) != 0U;
  defaults.outline_level_row = row_outline_max;
  defaults.outline_level_col = col_outline_max;
  return true;
}

std::size_t unwritable_format_default_count(const SheetFormatDefaults& defaults) {
  return (IsValidBaseColWidth(defaults.base_col_width) ? 0U : 1U) +
         (defaults.has_default_col_width && !IsValidDefaultColWidth(defaults.default_col_width) ? 1U : 0U) +
         (defaults.has_default_row_height && !IsValidDefaultRowHeight(defaults.default_row_height) ? 1U : 0U);
}

/// Emits BrtWsFmtInfo from the sheet's modelled `<sheetFormatPr>` values.
Expected<void, Error> emit_ws_fmt_info(std::vector<std::uint8_t>& dst, const SheetFormatDefaults& defaults,
                                       std::size_t /*sheet_index*/) {
  // A size Excel does not hold is written as the record's stand-in; valid sizes are truncated to its units.
  const std::uint16_t base_col_width = IsValidBaseColWidth(defaults.base_col_width)
                                           ? static_cast<std::uint16_t>(defaults.base_col_width)
                                           : kStandInBaseColumnWidth;
  const std::uint32_t dx_g_col =
      defaults.has_default_col_width && IsValidDefaultColWidth(defaults.default_col_width)
          ? static_cast<std::uint32_t>(std::floor(defaults.default_col_width * kColumnWidthUnits))
          : kAbsentDefaultColumnWidth;
  std::uint16_t miy_default_row_height = kCanonicalDefaultRowHeightTwips;
  std::uint32_t format_flags = 0U;
  if (defaults.has_default_row_height && IsValidDefaultRowHeight(defaults.default_row_height)) {
    miy_default_row_height = static_cast<std::uint16_t>(std::floor(defaults.default_row_height * kTwipsPerPoint));
    if (miy_default_row_height == 0U) {
      format_flags |= kWsFmtDyZero;  // An explicit zero height hides rows by default.
    }
  }
  if (defaults.custom_height) {
    format_flags |= kWsFmtUnsynced;
  }
  if (defaults.zero_height) {
    format_flags |= kWsFmtDyZero;
  }
  if (defaults.thick_top) {
    format_flags |= kWsFmtExAsc;
  }
  if (defaults.thick_bottom) {
    format_flags |= kWsFmtExDsc;
  }
  // The record holds outline levels up to 7, as Excel does; deeper levels are clamped.
  format_flags |= static_cast<std::uint32_t>(std::min(defaults.outline_level_row, kMaxOutlineLevel)) << 16U;
  format_flags |= static_cast<std::uint32_t>(std::min(defaults.outline_level_col, kMaxOutlineLevel)) << 24U;

  std::vector<std::uint8_t> formatting;
  emit_u32(formatting, dx_g_col);
  emit_u16(formatting, base_col_width);
  emit_u16(formatting, miy_default_row_height);
  emit_u32(formatting, format_flags);
  emit_record(dst, static_cast<std::uint16_t>(XlsbRecordType::BrtWsFmtInfo), formatting);
  return Expected<void, Error>::Ok();
}

bool decode_phonetic_info(ByteSpan payload, PhoneticProperties& out) {
  ByteSpan p = payload;
  auto font_or = read_u16(p);
  auto type_or = read_u32(p);
  auto alignment_or = read_u32(p);
  if (!font_or || !type_or || !alignment_or || p.size != 0U || type_or.value() > 3U || alignment_or.value() > 3U) {
    return false;
  }
  out.font_id = font_or.value();
  out.type = static_cast<std::uint8_t>(type_or.value());
  out.alignment = static_cast<std::uint8_t>(alignment_or.value());
  return true;
}

void emit_phonetic_info(std::vector<std::uint8_t>& dst, const Sheet& sheet,
                        const std::optional<PhoneticProperties>& absent) {
  std::optional<PhoneticProperties> props = sheet_phonetic_properties(sheet);
  if (!props) {
    props = absent;
  }
  if (!props) {
    return;
  }
  std::vector<std::uint8_t> payload;
  emit_u16(payload, props->font_id);
  emit_u32(payload, props->type);
  emit_u32(payload, props->alignment);
  emit_record(dst, kBrtPhoneticInfo, payload);
}

void set_sheet_uid(Sheet& sheet, const std::uint8_t* guid) {
  std::string attrs = sheet.root_extra_ns_attrs();
  append_xml_attr(attrs, "xmlns:mc", kNsMarkupCompat);
  append_xml_attr(attrs, "mc:Ignorable", "xr");
  append_xml_attr(attrs, "xmlns:xr", kNsXr);
  append_xml_attr(attrs, "xr:uid", FormatGuid(guid));
  sheet.set_root_extra_ns_attrs(std::move(attrs));
}

void emit_sheet_uid(std::vector<std::uint8_t>& dst, const Sheet& sheet, std::size_t sheet_index) {
  std::array<std::uint8_t, kGuidBytes> guid{};
  constexpr std::string_view kKey = " xr:uid=\"";
  const std::string& attrs = sheet.root_extra_ns_attrs();
  const std::size_t at = attrs.find(kKey);
  const std::size_t start = at == std::string::npos ? at : at + kKey.size();
  const std::size_t end = start == std::string::npos ? start : attrs.find('"', start);
  if (end == std::string::npos || !ParseGuid(std::string_view(attrs).substr(start, end - start), guid)) {
    // u32 0, u32 1, u32 position, u32 0.
    guid = {};
    guid[4] = 1U;
    for (std::size_t i = 0; i < 4U; ++i) {
      guid[8U + i] = static_cast<std::uint8_t>((sheet_index >> (8U * i)) & 0xFFU);
    }
  }
  emit_acuid(dst, kAcUidBeginPayload, guid);
}

}  // namespace xlsb
}  // namespace io
}  // namespace formulon
