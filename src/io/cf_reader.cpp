//
// Implementation of the conditional-formatting reader. See cf_reader.h
// for the public contract.

#include "io/cf_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "io/cell_parser.h"
#include "io/cf_attr_names.h"
#include "io/color_spec_xml.h"
#include "io/future_functions.h"
#include "io/sqref_text.h"
#include "io/styles_reader.h"
#include "io/styles_writer.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "parser/formula_prefix.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "utils/xsd_bool.h"
#include "workbook.h"

namespace formulon::io {
namespace {

cf::IconSetName ParseIconSetName(std::string_view text) {
  for (std::size_t i = 0; i < cf::kIconSetNames.size(); ++i) {
    if (cf::kIconSetNames[i] == text) {
      return static_cast<cf::IconSetName>(i);
    }
  }
  // The schema default, which Excel omits the attribute for.
  return cf::IconSetName::Three_TrafficLights1;
}

/// True when `text` is absent or names one of the modelled icon sets, so
/// `ParseIconSetName` reports what the file says rather than the default.
bool IsModelledIconSetName(std::string_view text) {
  return text.empty() || std::find(cf::kIconSetNames.begin(), cf::kIconSetNames.end(), text) != cf::kIconSetNames.end();
}

/// Decodes one sqref token (see `parse_sqref_token`) into a `CFCellRange`.
/// Returns `kIoSheetCorrupt` for unparseable input — the caller either folds
/// it into the surrounding sqref error or skips the block.
Expected<cf::CFCellRange, Error> ParseA1Range(std::string_view ref) {
  MergeRange rect;
  if (!parse_sqref_token(ref, &rect)) {
    std::string ctx("context=cf_reader ref=");
    ctx.append(ref);
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "conditionalFormatting: sqref token unparseable",
                      std::move(ctx));
  }
  cf::CFCellRange out{};
  out.first = {rect.first_row, rect.first_col};
  out.last = {rect.last_row, rect.last_col};
  return out;
}

/// Splits a whitespace-separated sqref attribute into individual A1
/// range tokens and decodes each. Returns `kIoSheetCorrupt` on the
/// first unparseable token.
Expected<std::vector<cf::CFCellRange>, Error> ParseSqref(std::string_view sqref) {
  std::vector<cf::CFCellRange> out;
  std::size_t pos = 0;
  std::string_view tok;
  while (next_sqref_token(sqref, &pos, &tok)) {
    ASSIGN_OR_RETURN(auto range, ParseA1Range(tok));
    out.push_back(range);
  }
  if (out.empty()) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "conditionalFormatting: sqref attribute is empty",
                      "context=cf_reader");
  }
  return out;
}

/// Parses a `<color rgb="AARRGGBB">` attribute into a `cf::Color`. The
/// alpha channel is optional in the spec (some Excel exports drop it
/// for fully-opaque colours, emitting `RRGGBB` only); both 6- and 8-hex
/// forms are accepted. Returns opaque black on malformed input — the
/// caller is free to drop the rule, but in practice CF colours are
/// either valid or absent.
///
/// The hex-decoding loop is shared with `styles_reader.cpp` via
/// `parse_argb_hex()` in `xml_utils.h`; this wrapper only unpacks the
/// packed `0xAARRGGBB` value into the `cf::Color` channels.
cf::Color ParseRgbColor(std::string_view rgb) {
  // 0xFF000000 (opaque black) preserves the legacy fallback for every
  // malformed case: empty string, wrong length, or non-hex character.
  const std::uint32_t packed = parse_argb_hex(rgb, 0xFF000000U);
  cf::Color out{};
  out.a = static_cast<std::uint8_t>((packed >> 24U) & 0xFFU);
  out.r = static_cast<std::uint8_t>((packed >> 16U) & 0xFFU);
  out.g = static_cast<std::uint8_t>((packed >> 8U) & 0xFFU);
  out.b = static_cast<std::uint8_t>(packed & 0xFFU);
  return out;
}

/// Reads a CF `<color>`-like element. `theme` / `indexed` / `auto` are kept as
/// a `ColorSpec` (resolved at evaluation time); `rgb` stays literal.
cf::Color ReadColor(const pugi::xml_node& node) {
  const ColorSpec spec = read_color_spec(node);
  if (spec.kind != ColorSpec::Kind::kNone && spec.kind != ColorSpec::Kind::kRgb) {
    cf::Color out{};
    out.spec = spec;
    return out;
  }
  return ParseRgbColor(attr_str(node, "rgb"));
}

cf::CfValueObject ReadCfvo(const pugi::xml_node& cfvo) {
  cf::CfValueObject out{};
  out.type = enum_from_name(kCfvoTypeNames, attr_str(cfvo, "type"), cf::CfvoType::Number);
  out.value = attr_str(cfvo, "val");
  if (cf::cfvo_holds_formula(out)) {
    out.value = canonical_feature_formula(out.value);
  }
  out.gte = read_xsd_bool(cfvo, "gte", true);
  return out;
}

/// The most `<cfvo>` a list is cut from: Excel raises the repair prompt on a longer icon set.
constexpr std::size_t kTrimmableCfvos = 5U;

/// Cuts a loaded colour scale to the stops Excel saves: its colours up to three, with as many thresholds. One with
/// fewer thresholds than that, which Excel opens and refuses to save, stays as read.
void TrimColorScale(cf::ColorScaleSpec* scale) {
  const std::size_t stops = std::min<std::size_t>(scale->colors.size(), 3U);
  if (stops >= 2U && scale->thresholds.size() >= stops && scale->thresholds.size() <= kTrimmableCfvos) {
    scale->thresholds.resize(stops);
    scale->colors.resize(stops);
  }
}

/// Cuts a loaded icon set to the one threshold per icon Excel saves; the floor counts as the first.
void TrimIconSet(cf::IconSetSpec* set) {
  const std::size_t boundaries = cf::icon_count(set->name) - 1U;
  if (set->thresholds.size() > boundaries && set->thresholds.size() < kTrimmableCfvos) {
    set->thresholds.resize(boundaries);
  }
}

void ReadColorScale(const pugi::xml_node& scale, cf::ColorScaleSpec* out) {
  for (pugi::xml_node child = scale.first_child(); child; child = child.next_sibling()) {
    const std::string_view name = child.name();
    if (name == "cfvo") {
      out->thresholds.push_back(ReadCfvo(child));
    } else if (name == "color") {
      out->colors.push_back(ReadColor(child));
    }
  }
  TrimColorScale(out);
}

/// An unsigned attribute held in an int32 field; a value past int32 reads as absent, like malformed text.
std::int32_t UnsignedAttrAsI32(const pugi::xml_node& node, const char* name, std::int32_t def) {
  const std::uint32_t value = attr_u32(node, name, static_cast<std::uint32_t>(def));
  return value <= static_cast<std::uint32_t>(std::numeric_limits<std::int32_t>::max())
             ? static_cast<std::int32_t>(value)
             : def;
}

void ReadDataBar(const pugi::xml_node& bar, cf::DataBarSpec* out) {
  // Excel draws a bar without an x14 counterpart with no axis: every bar,
  // negative ones included, grows from the left edge. `ApplyX14DataBarOverlay`
  // replaces this with the extension's own axis setting.
  out->axis_position = cf::DataBarAxisPosition::None;
  std::size_t color_idx = 0;
  std::size_t cfvo_idx = 0;
  for (pugi::xml_node child = bar.first_child(); child; child = child.next_sibling()) {
    const std::string_view name = child.name();
    if (name == "cfvo") {
      if (cfvo_idx == 0) {
        out->min = ReadCfvo(child);
      } else if (cfvo_idx == 1) {
        out->max = ReadCfvo(child);
      }
      ++cfvo_idx;
    } else if (name == "color") {
      // Legacy `<dataBar>` (pre-2010) carries one `<color>` element used
      // as the positive fill for every bar, negative ones included.
      if (color_idx == 0) {
        out->fill = ReadColor(child);
        out->negative_fill = out->fill;
      }
      ++color_idx;
    }
  }
  // A malformed or out-of-range length reads as absent.
  if (const std::optional<std::uint32_t> parsed = parse_xml_u32_attr_strict(bar.attribute("minLength"));
      parsed && *parsed <= 100U) {
    out->min_length_pct = static_cast<std::uint8_t>(*parsed);
  }
  if (const std::optional<std::uint32_t> parsed = parse_xml_u32_attr_strict(bar.attribute("maxLength"));
      parsed && *parsed <= 100U) {
    out->max_length_pct = static_cast<std::uint8_t>(*parsed);
  }
  if (const pugi::xml_attribute show_value = bar.attribute("showValue"); show_value) {
    out->show_value = read_xsd_bool(show_value, out->show_value);
  }
}

/// Overlays a `<x14:dataBar>` extension element (Excel 2010+) onto a
/// `DataBarSpec` already populated from the legacy `<dataBar>` element.
/// The x14 extension is the only place negative-fill / negative-border /
/// axis colour+position / gradient-vs-solid are expressed; the legacy
/// schema has no attributes for them, so the pre-overlay `DataBarSpec`
/// carries only the pre-2010 rendering (`negative_fill == fill`,
/// `axis_position == None`, `gradient == true`).
void ApplyX14DataBarOverlay(const pugi::xml_node& x14_bar, cf::DataBarSpec* out) {
  if (const pugi::xml_attribute gradient = x14_bar.attribute("gradient"); gradient) {
    out->gradient = read_xsd_bool(gradient, out->gradient);
  }
  const std::string_view direction = attr_str(x14_bar, "direction");
  out->direction = direction == "leftToRight"   ? cf::DataBarDirection::LeftToRight
                   : direction == "rightToLeft" ? cf::DataBarDirection::RightToLeft
                                                : cf::DataBarDirection::Context;
  const std::string_view axis_position = attr_str(x14_bar, "axisPosition");
  if (axis_position == "middle") {
    out->axis_position = cf::DataBarAxisPosition::Middle;
  } else if (axis_position == "none") {
    out->axis_position = cf::DataBarAxisPosition::None;
  } else {
    // "automatic", absent, or any unrecognised token: fold to the
    // schema default.
    out->axis_position = cf::DataBarAxisPosition::Automatic;
  }
  for (pugi::xml_node child = x14_bar.first_child(); child; child = child.next_sibling()) {
    const std::string_view name = child.name();
    if (name == "x14:negativeFillColor") {
      out->negative_fill = ReadColor(child);
    } else if (name == "x14:negativeBorderColor") {
      out->negative_border = ReadColor(child);
    } else if (name == "x14:axisColor") {
      out->axis_color = ReadColor(child);
    } else if (name == "x14:borderColor") {
      out->border = ReadColor(child);
    }
  }
  // `negativeBarColorSameAsPositive="1"` overrides any explicit
  // `<x14:negativeFillColor>` sibling (Excel does not emit both, but a
  // hand-edited file could; the flag wins per the CT_DataBar schema).
  if (read_xsd_bool(x14_bar, "negativeBarColorSameAsPositive", false)) {
    out->negative_fill = out->fill;
  }
  // The element's own lengths; an absent or malformed one is the default 10/90. A linked bar settles them against
  // its legacy element (`cf::settle_data_bar_lengths`).
  const auto length = [&x14_bar](const char* name, std::uint8_t fallback) {
    const std::optional<std::uint32_t> parsed = parse_xml_u32_attr_strict(x14_bar.attribute(name));
    return parsed && *parsed <= 100U ? static_cast<std::uint8_t>(*parsed) : fallback;
  };
  out->min_length_pct = length("minLength", cf::kDefaultDataBarMinLengthPct);
  out->max_length_pct = length("maxLength", cf::kDefaultDataBarMaxLengthPct);
}

/// Returns the x14 rule id a legacy `<cfRule>` points at, or an empty
/// string when it points at none.
///
/// Excel expresses the link as a nested
/// `<extLst><ext uri="{B025F937-...}"><x14:id>{GUID}</x14:id>`, NOT as an
/// `id` attribute on the `<cfRule>` itself. Both spellings appear in the
/// wild, but only the nested one survives Excel: opening a file that uses
/// the attribute form and saving it back strips the attribute and drops
/// the orphaned worksheet-level x14 block entirely in Excel 365 (macOS).
/// The attribute is still accepted here as
/// a lenient fallback -- it costs one lookup and keeps hand-written files
/// working -- but the nested form is what real input uses and therefore
/// what decides. The id is returned upper case, as Excel saves it.
std::string ReadX14RuleId(const pugi::xml_node& rule) {
  for (pugi::xml_node ext_lst = rule.child("extLst"); ext_lst; ext_lst = ext_lst.next_sibling("extLst")) {
    for (pugi::xml_node ext = ext_lst.child("ext"); ext; ext = ext.next_sibling("ext")) {
      if (const pugi::xml_node id = ext.child("x14:id"); id) {
        std::string text;
        AppendOoxmlTextUnescaped(text, id.child_value());
        if (!text.empty()) {
          return strings::to_ascii_upper(text);
        }
      }
    }
  }
  return strings::to_ascii_upper(attr_str(rule, "id"));
}

/// Upper-cases the text of every `<x14:id>` link in a captured rule `<extLst>`, matching `ReadX14RuleId`.
std::string UpperX14IdLinks(std::string raw) {
  constexpr std::string_view kOpen = "<x14:id>";
  constexpr std::string_view kClose = "</x14:id>";
  for (std::size_t at = raw.find(kOpen); at != std::string::npos; at = raw.find(kOpen, at)) {
    at += kOpen.size();
    const std::size_t end = raw.find(kClose, at);
    if (end == std::string::npos) {
      break;
    }
    for (; at < end; ++at) {
      raw[at] = strings::ascii_to_upper(raw[at]);
    }
  }
  return raw;
}

/// Builds an `id -> <x14:cfRule>` lookup from the worksheet-level
/// `<extLst><ext><x14:conditionalFormattings>` overlay (Excel 2010+).
/// Each `<x14:cfRule type="dataBar|iconSet" id="{GUID}">` cross-references a
/// legacy `<cfRule id="{GUID}">` (see `CFRule::id`); `read_conditional_
/// formats` applies the match via `ApplyX14DataBarOverlay` or
/// `ApplyX14IconSetOverlay`. Returns an empty map when the sheet carries no
/// such overlay (pre-2010 files, or files with no such rules at all).
std::unordered_map<std::string, pugi::xml_node> CollectX14RuleOverlay(const pugi::xml_node& worksheet) {
  std::unordered_map<std::string, pugi::xml_node> out;
  const pugi::xml_node ext_lst = worksheet.child("extLst");
  if (!ext_lst) {
    return out;
  }
  for (pugi::xml_node ext = ext_lst.child("ext"); ext; ext = ext.next_sibling("ext")) {
    const pugi::xml_node formattings = ext.child("x14:conditionalFormattings");
    if (!formattings) {
      continue;
    }
    for (pugi::xml_node block = formattings.child("x14:conditionalFormatting"); block;
         block = block.next_sibling("x14:conditionalFormatting")) {
      for (pugi::xml_node rule = block.child("x14:cfRule"); rule; rule = rule.next_sibling("x14:cfRule")) {
        std::string id = strings::to_ascii_upper(attr_str(rule, "id"));
        if (!id.empty()) {
          // Excel applies the last payload of a repeated id.
          out.insert_or_assign(std::move(id), rule);
        }
      }
    }
  }
  return out;
}

/// Reads the per-level `<x14:cfIcon>` children of an `<x14:iconSet>`.
std::vector<cf::CfIcon> ReadX14CfIcons(const pugi::xml_node& x14_icon_set) {
  std::vector<cf::CfIcon> icons;
  for (pugi::xml_node icon = x14_icon_set.child("x14:cfIcon"); icon; icon = icon.next_sibling("x14:cfIcon")) {
    icons.push_back(cf::CfIcon{std::string(attr_str(icon, "iconSet")), UnsignedAttrAsI32(icon, "iconId", 0)});
  }
  return icons;
}

/// Reads an `<x14:cfvo>`: its value is an `<xm:f>` child, not a `val` attribute.
cf::CfValueObject ReadX14Cfvo(const pugi::xml_node& cfvo) {
  cf::CfValueObject out{};
  out.type = enum_from_name(kCfvoTypeNames, attr_str(cfvo, "type"), cf::CfvoType::Number);
  AppendOoxmlTextUnescaped(out.value, cfvo.child("xm:f").text().get());
  if (cf::cfvo_holds_formula(out)) {
    out.value = canonical_feature_formula(out.value);
  }
  out.gte = read_xsd_bool(cfvo, "gte", true);
  return out;
}

void ReadIconSet(const pugi::xml_node& iset, cf::IconSetSpec* out) {
  out->name = ParseIconSetName(attr_str(iset, "iconSet"));
  // The legacy element takes only the ECMA sets; Excel reads an x14-only name there as the default set.
  if (cf::is_x14_icon_set(out->name)) {
    out->name = cf::IconSetName::Three_TrafficLights1;
  }
  // OOXML defaults: reverse=false, showValue=true, percent=true. The
  // current struct defaults map directly through `read_xsd_bool(_, _, def)`.
  out->reverse = read_xsd_bool(iset, "reverse", out->reverse);
  out->show_value = read_xsd_bool(iset, "showValue", out->show_value);
  out->percent = read_xsd_bool(iset, "percent", out->percent);
  // OOXML emits N `<cfvo>` children for an N-icon set: the floor of the
  // lowest icon's bucket, then the N-1 boundaries between buckets.
  bool floor_read = false;
  for (pugi::xml_node cfvo = iset.child("cfvo"); cfvo; cfvo = cfvo.next_sibling("cfvo")) {
    if (!floor_read) {
      out->floor = ReadCfvo(cfvo);
      floor_read = true;
      continue;
    }
    out->thresholds.push_back(ReadCfvo(cfvo));
  }
  TrimIconSet(out);
}

/// Reads the attributes `<cfRule>` and `<x14:cfRule>` share: type,
/// priority, stopIfTrue and the per-type settings.
void ReadCfRuleAttributes(const pugi::xml_node& rule, cf::CFRule* rule_out) {
  cf::CFRule& out = *rule_out;
  out.type = enum_from_name(kCfRuleTypeNames, attr_str(rule, "type"), cf::RuleType::Expression);
  out.priority = attr_i32(rule, "priority", 1);
  out.stop_if_true = read_xsd_bool(rule, "stopIfTrue", false);
  if (out.type == cf::RuleType::CellIs) {
    out.op = enum_from_name(kCfCellIsOperatorNames, attr_str(rule, "operator"), cf::CellIsOperator::Equal);
  }
  if (out.type == cf::RuleType::TimePeriod) {
    out.time_period = enum_from_name(kCfTimePeriodNames, attr_str(rule, "timePeriod"), cf::TimePeriod::Today);
  }
  if (out.type == cf::RuleType::Top10) {
    out.rank = UnsignedAttrAsI32(rule, "rank", 10);
    out.percent = read_xsd_bool(rule, "percent", false);
    out.bottom = read_xsd_bool(rule, "bottom", false);
  }
  if (out.type == cf::RuleType::AboveAverage) {
    // `aboveAverage` defaults to true in the OOXML spec.
    out.above_average = read_xsd_bool(rule, "aboveAverage", true);
    out.equal_average = read_xsd_bool(rule, "equalAverage", false);
    if (rule.attribute("stdDev")) {
      out.std_dev = attr_f64(rule, "stdDev");
    }
  }
  if (out.type == cf::RuleType::ContainsText || out.type == cf::RuleType::NotContainsText ||
      out.type == cf::RuleType::BeginsWith || out.type == cf::RuleType::EndsWith) {
    // An absent attribute stays absent; `text=""` is kept as the empty string.
    if (rule.attribute("text")) {
      out.text = attr_str(rule, "text");
    }
  }
}

/// Fills a rule's two formula slots from its formula children in document order, as Excel reads both the legacy
/// `<formula>` and the x14 `<xm:f>`: an empty one is absent, and an empty first before a second leaves that one first.
class RuleFormulaSlots {
 public:
  void add(std::string_view body, cf::CFRule* out) {
    if (body.empty()) {
      first_empty_ = first_empty_ || index_ == 0U;
    } else if (index_ == 0U) {
      out->formula1 = canonical_feature_formula(body);
    } else if (index_ == 1U) {
      out->formula2 = canonical_feature_formula(body);
    }
    ++index_;
  }

  void finish(cf::CFRule* out) {
    if (index_ == 2U && first_empty_ && out->formula2.has_value()) {
      out->formula1 = std::move(out->formula2);
      out->formula2.reset();
    }
  }

 private:
  std::size_t index_ = 0;
  bool first_empty_ = false;
};

cf::CFRule ReadCfRule(const pugi::xml_node& rule) {
  cf::CFRule out;
  ReadCfRuleAttributes(rule, &out);
  if (const std::optional<std::uint32_t> dxf_id = parse_xml_u32_attr_strict(rule.attribute("dxfId"))) {
    out.dxf_id = *dxf_id;
  }
  out.id = ReadX14RuleId(rule);

  // Children: <formula>, <colorScale>, <dataBar>, <iconSet> (mutually
  // exclusive at the visual-payload level).
  //
  // `cf::CFRule` declares at most one of the three visual payloads
  // engaged, and its consumers rely on that. A document spelling several
  // in one `<cfRule>` therefore keeps the payload the rule's `type`
  // names, or the first one present when `type` names none of them.
  bool visual_engaged = false;
  const auto engage_visual = [&out, &visual_engaged](cf::RuleType kind) {
    if (visual_engaged && out.type != kind) {
      return false;
    }
    out.color_scale.reset();
    out.data_bar.reset();
    out.icon_set.reset();
    visual_engaged = true;
    return true;
  };
  RuleFormulaSlots formulas;
  for (pugi::xml_node child = rule.first_child(); child; child = child.next_sibling()) {
    const std::string_view name = child.name();
    if (name == "formula") {
      // `child.text().get()` has already undergone XML entity decoding;
      // `AppendOoxmlTextUnescaped` additionally decodes the OOXML
      // `_xHHHH_` control-character escapes the writer emits for this
      // slot (`AppendXmlEscaped` in cf_writer.cpp), matching every other
      // element-text reader.
      std::string body;
      ReadFormulaElementText(body, child);
      formulas.add(body, &out);
    } else if (name == "colorScale") {
      if (engage_visual(cf::RuleType::ColorScale)) {
        cf::ColorScaleSpec spec;
        ReadColorScale(child, &spec);
        out.color_scale = std::move(spec);
      }
    } else if (name == "dataBar") {
      if (engage_visual(cf::RuleType::DataBar)) {
        cf::DataBarSpec spec;
        ReadDataBar(child, &spec);
        out.data_bar = std::move(spec);
      }
    } else if (name == "iconSet") {
      if (engage_visual(cf::RuleType::IconSet)) {
        cf::IconSetSpec spec;
        ReadIconSet(child, &spec);
        out.icon_set = std::move(spec);
      }
    }
  }
  formulas.finish(&out);

  // `CT_CfRule`'s schema-trailing `extLst?`: captured rather than interpreted
  // (see `CFRule::ext_lst_raw`), its x14 link upper case like `out.id`.
  if (const pugi::xml_node ext_lst = rule.child("extLst"); ext_lst) {
    out.ext_lst_raw = UpperX14IdLinks(raw_xml(ext_lst));
  }

  return out;
}

/// True when `type` is one of the `ST_CfType` spellings the model has.
bool IsModelledRuleType(std::string_view type) {
  for (const EnumName& entry : kCfRuleTypeNames) {
    if (entry.name == type) {
      return true;
    }
  }
  return false;
}

/// The index of a `<dxfs>` entry equal to `dxf` (as the writer emits them),
/// appending `dxf` when none is. Empty when `dxf` sets nothing.
std::optional<std::uint32_t> RegisterDxf(DifferentialFormat dxf, std::vector<DifferentialFormat>* dxfs) {
  const std::string body = dxf_body_fragment(dxf);
  if (body.empty()) {
    return std::nullopt;
  }
  for (std::size_t i = 0; i < dxfs->size(); ++i) {
    if (dxf_body_fragment((*dxfs)[i]) == body) {
      return static_cast<std::uint32_t>(i);
    }
  }
  dxfs->push_back(std::move(dxf));
  return static_cast<std::uint32_t>(dxfs->size() - 1U);
}

/// Reads an `<x14:cfRule>` Excel stores in the extension alone (a rule naming
/// another sheet, a custom icon set) into the model, or nothing when the
/// model cannot hold it. Its inline `<x14:dxf>` joins `dxfs` when given; one
/// the styles reader refuses fails the read.
Expected<std::optional<cf::CFRule>, Error> ReadX14OnlyRule(const pugi::xml_node& rule,
                                                           std::vector<DifferentialFormat>* dxfs) {
  const std::string_view type = attr_str(rule, "type");
  if (!IsModelledRuleType(type)) {
    return std::optional<cf::CFRule>();
  }
  cf::CFRule out;
  ReadCfRuleAttributes(rule, &out);
  // Excel saves an x14 rule id upper case whatever case the file gave it.
  out.id = strings::to_ascii_upper(attr_str(rule, "id"));
  if (out.type == cf::RuleType::ColorScale) {
    const pugi::xml_node scale = rule.child("x14:colorScale");
    if (!scale) {
      return std::optional<cf::CFRule>();
    }
    cf::ColorScaleSpec spec;
    for (pugi::xml_node child = scale.first_child(); child; child = child.next_sibling()) {
      const std::string_view name = child.name();
      if (name == "x14:cfvo") {
        spec.thresholds.push_back(ReadX14Cfvo(child));
      } else if (name == "x14:color") {
        spec.colors.push_back(ReadColor(child));
      }
    }
    TrimColorScale(&spec);
    out.color_scale = std::move(spec);
    return std::optional<cf::CFRule>(std::move(out));
  }
  if (out.type == cf::RuleType::DataBar) {
    const pugi::xml_node bar = rule.child("x14:dataBar");
    if (!bar) {
      return std::optional<cf::CFRule>();
    }
    cf::DataBarSpec spec;
    bool min_read = false;
    for (pugi::xml_node cfvo : bar.children("x14:cfvo")) {
      (min_read ? spec.max : spec.min) = ReadX14Cfvo(cfvo);
      min_read = true;
    }
    if (const pugi::xml_node fill = bar.child("x14:fillColor"); fill) {
      spec.fill = ReadColor(fill);
    }
    spec.negative_fill = spec.fill;
    spec.show_value = read_xsd_bool(bar, "showValue", spec.show_value);
    ApplyX14DataBarOverlay(bar, &spec);
    out.data_bar = std::move(spec);
    return std::optional<cf::CFRule>(std::move(out));
  }
  if (out.type == cf::RuleType::IconSet) {
    const pugi::xml_node iset = rule.child("x14:iconSet");
    if (!iset || !x14_cf_rule_model_can_hold(rule)) {
      return std::optional<cf::CFRule>();
    }
    out.icon_set = read_x14_icon_set(iset);
    if (out.icon_set->custom_icons.empty()) {
      TrimIconSet(&*out.icon_set);
    }
    return std::optional<cf::CFRule>(std::move(out));
  }
  RuleFormulaSlots formulas;
  for (pugi::xml_node f : rule.children("xm:f")) {
    std::string body;
    AppendOoxmlTextUnescaped(body, f.text().get());
    formulas.add(body, &out);
  }
  formulas.finish(&out);
  if (const pugi::xml_node dxf = rule.child("x14:dxf"); dxf && dxfs != nullptr) {
    ASSIGN_OR_RETURN(DifferentialFormat format, read_dxf(dxf));
    out.dxf_id = RegisterDxf(std::move(format), dxfs);
  }
  return std::optional<cf::CFRule>(std::move(out));
}

// Drops the qualifier that resolves to the CF's own sheet, as Excel does on load.
class OwnSheetQualifierStripper final : public parser::RefTransform {
 public:
  OwnSheetQualifierStripper(const Workbook& wb, std::size_t own_sheet) : wb_(wb), own_sheet_(own_sheet) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    parser::Reference out = ref;
    if (!out.sheet.empty() && is_own(out.sheet)) {
      out.sheet = {};
      out.sheet_quoted = false;
    }
    return out;
  }

  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    return std::make_pair(*apply(lhs), *apply(rhs));
  }

  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override {
    return Ref3DSheetSpan{begin, end, is_own(begin) && is_own(end)};
  }

 private:
  bool is_own(std::string_view sheet) const noexcept { return wb_.sheet_index_by_name(sheet) == own_sheet_; }

  const Workbook& wb_;
  std::size_t own_sheet_;
};

}  // namespace

Expected<std::vector<cf::ConditionalFormat>, Error> read_conditional_formats(const pugi::xml_node& worksheet,
                                                                             ReadDiagnostics* diagnostics,
                                                                             std::vector<DifferentialFormat>* dxfs,
                                                                             std::vector<std::size_t>* adopted_x14) {
  std::vector<cf::ConditionalFormat> out;
  const std::unordered_map<std::string, pugi::xml_node> x14_rules = CollectX14RuleOverlay(worksheet);
  for (pugi::xml_node block = worksheet.child("conditionalFormatting"); block;
       block = block.next_sibling("conditionalFormatting")) {
    // A conditional-formatting block is a presentation-only overlay; a
    // single malformed block (missing or unparseable `sqref`) must not
    // reject the whole workbook. Skip the offending block with a WARN
    // diagnostic and continue, mirroring how other optional parts
    // degrade. Genuine sheet data is read by a separate reader and is
    // unaffected by this scope.
    const pugi::xml_attribute sqref_attr = block.attribute("sqref");
    if (!sqref_attr) {
      StructuredLog("io.cf.skip")
          .field("reason", std::string_view("sqref attribute missing"))
          .error_code(FormulonErrorCode::kIoSheetCorrupt)
          .warn();
      if (diagnostics != nullptr) {
        ++diagnostics->skipped_feature_count;
      }
      continue;
    }
    auto ranges_or = ParseSqref(sqref_attr.value());
    if (!ranges_or) {
      StructuredLog("io.cf.skip")
          .field("reason", std::string_view("sqref unparseable"))
          .field("sqref", std::string_view(sqref_attr.value()))
          .error_code(FormulonErrorCode::kIoSheetCorrupt)
          .warn();
      if (diagnostics != nullptr) {
        ++diagnostics->skipped_feature_count;
      }
      continue;
    }
    cf::ConditionalFormat cfmt;
    cfmt.sqref = std::move(ranges_or.value());
    cfmt.pivot_scope = read_xsd_bool(block, "pivot", false);
    for (pugi::xml_node rule = block.child("cfRule"); rule; rule = rule.next_sibling("cfRule")) {
      cf::CFRule parsed = ReadCfRule(rule);
      if (!parsed.id.empty()) {
        if (const auto it = x14_rules.find(parsed.id); it != x14_rules.end()) {
          if (parsed.type == cf::RuleType::DataBar && parsed.data_bar.has_value()) {
            if (const pugi::xml_node bar = it->second.child("x14:dataBar"); bar) {
              const std::uint8_t legacy_min = parsed.data_bar->min_length_pct;
              const std::uint8_t legacy_max = parsed.data_bar->max_length_pct;
              ApplyX14DataBarOverlay(bar, &*parsed.data_bar);
              cf::settle_data_bar_lengths(*parsed.data_bar, legacy_min, legacy_max);
              const pugi::xml_node x14_min = bar.child("x14:cfvo");
              const pugi::xml_node x14_max = x14_min ? x14_min.next_sibling("x14:cfvo") : pugi::xml_node();
              if (x14_max) {
                cf::settle_data_bar_bounds(*parsed.data_bar, ReadX14Cfvo(x14_min).type, ReadX14Cfvo(x14_max).type);
              }
            }
          } else if (parsed.type == cf::RuleType::IconSet && parsed.icon_set.has_value()) {
            parsed.icon_set->custom_icons = ReadX14CfIcons(it->second.child("x14:iconSet"));
          }
        }
      }
      cfmt.rules.push_back(std::move(parsed));
    }
    // `CT_ConditionalFormatting`'s schema-trailing `extLst?`: a sibling of
    // the block's `<cfRule>` children, captured verbatim (see
    // `ConditionalFormat::ext_lst_raw`).
    if (const pugi::xml_node ext_lst = block.child("extLst"); ext_lst) {
      cfmt.ext_lst_raw = raw_xml(ext_lst);
    }
    out.push_back(std::move(cfmt));
  }
  // An x14-only rule (priority, no legacy link) the model can hold is adopted, two sharing an id included, as
  // Excel saves them; any other (an unknown icon set) stays captured. `adopted_x14` gets each adopted rule's position
  // among the `<x14:cfRule>` elements in document order, for `strip_x14_cf_rules`.
  std::unordered_set<std::string> linked;
  for (const cf::ConditionalFormat& cfmt : out) {
    for (const cf::CFRule& rule : cfmt.rules) {
      linked.insert(rule.id);
    }
  }
  std::size_t position = 0;
  for (pugi::xml_node ext : worksheet.child("extLst").children("ext")) {
    for (pugi::xml_node formattings : ext.children("x14:conditionalFormattings")) {
      for (pugi::xml_node block : formattings.children("x14:conditionalFormatting")) {
        auto ranges_or = ParseSqref(block.child("xm:sqref").text().get());
        cf::ConditionalFormat cfmt;
        cfmt.pivot_scope = read_xsd_bool(block, "pivot", false);
        for (pugi::xml_node rule : block.children("x14:cfRule")) {
          const std::size_t at = position++;
          const std::string id = strings::to_ascii_upper(attr_str(rule, "id"));
          if (!ranges_or || id.empty() || !rule.attribute("priority") || linked.count(id) != 0U) {
            continue;
          }
          ASSIGN_OR_RETURN(std::optional<cf::CFRule> parsed, ReadX14OnlyRule(rule, dxfs));
          if (!parsed.has_value()) {
            continue;
          }
          if (adopted_x14 != nullptr) {
            adopted_x14->push_back(at);
          }
          cfmt.rules.push_back(std::move(*parsed));
        }
        if (!cfmt.rules.empty()) {
          cfmt.sqref = std::move(ranges_or.value());
          out.push_back(std::move(cfmt));
        }
      }
    }
  }
  return out;
}

std::string canonical_feature_formula(std::string_view stored) {
  return parser::spell_storage_operators(parser::strip_storage_prefixes(
      parser::spell_udf_callees_as_builtin(parser::spell_bare_calls_as_udf(stored, &bare_call_reads_as_udf),
                                           &stored_call_is_builtin),
      &stored_prefix_strips_on_read, &stored_call_is_builtin));
}

void ingest_feature_formulas(Workbook& wb, Workbook::FormulaSource source, ExcelHost host) {
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    Sheet& sheet = wb.sheet(i);
    const OwnSheetQualifierStripper strip_own_sheet(wb, i);
    const auto ingest_rule_formula = [&](std::string& formula) {
      if (!formula.empty()) {
        formula = wb.ingest_stored_formula(formula, source, Workbook::UnknownQualifierBinding::kRule, host);
        parser::FormulaRewriteResult stripped = parser::rewrite_formula(formula, strip_own_sheet);
        if (stripped.changed && !stripped.error) {
          // A collapsed own-sheet 3-D span leaves `Sheet3!ref`; strip that too.
          parser::FormulaRewriteResult again = parser::rewrite_formula(stripped.text, strip_own_sheet);
          formula = (again.changed && !again.error) ? std::move(again.text) : std::move(stripped.text);
        }
      }
    };
    const auto ingest_cfvo = [&ingest_rule_formula](cf::CfValueObject& cfvo) {
      if (cf::cfvo_holds_formula(cfvo)) {
        ingest_rule_formula(cfvo.value);
      }
    };
    for (cf::ConditionalFormat& format : sheet.mutable_conditional_formats()) {
      for (cf::CFRule& rule : format.rules) {
        if (rule.formula1.has_value()) {
          ingest_rule_formula(*rule.formula1);
        }
        if (rule.formula2.has_value()) {
          ingest_rule_formula(*rule.formula2);
        }
        if (rule.color_scale.has_value()) {
          for (cf::CfValueObject& cfvo : rule.color_scale->thresholds) {
            ingest_cfvo(cfvo);
          }
        }
        if (rule.data_bar.has_value()) {
          ingest_cfvo(rule.data_bar->min);
          ingest_cfvo(rule.data_bar->max);
        }
        if (rule.icon_set.has_value()) {
          ingest_cfvo(rule.icon_set->floor);
          for (cf::CfValueObject& cfvo : rule.icon_set->thresholds) {
            ingest_cfvo(cfvo);
          }
        }
      }
    }
    for (DataValidation& validation : sheet.mutable_validations()) {
      ingest_rule_formula(validation.formula1);
      ingest_rule_formula(validation.formula2);
    }
  }
}

void apply_x14_data_bar_overlay(const pugi::xml_node& x14_bar, cf::DataBarSpec* out) {
  ApplyX14DataBarOverlay(x14_bar, out);
}

bool x14_cf_rule_model_can_hold(const pugi::xml_node& rule) {
  const std::string_view type = attr_str(rule, "type");
  if (type == "dataBar") {
    return true;
  }
  return type == "iconSet" && IsModelledIconSetName(attr_str(rule.child("x14:iconSet"), "iconSet"));
}

cf::CfValueObject read_x14_cfvo(const pugi::xml_node& x14_cfvo) {
  return ReadX14Cfvo(x14_cfvo);
}

cf::IconSetSpec read_x14_icon_set(const pugi::xml_node& x14_icon_set) {
  cf::IconSetSpec spec;
  spec.name = ParseIconSetName(attr_str(x14_icon_set, "iconSet"));
  spec.reverse = read_xsd_bool(x14_icon_set, "reverse", spec.reverse);
  spec.show_value = read_xsd_bool(x14_icon_set, "showValue", spec.show_value);
  spec.percent = read_xsd_bool(x14_icon_set, "percent", spec.percent);
  bool floor_read = false;
  for (pugi::xml_node cfvo : x14_icon_set.children("x14:cfvo")) {
    (floor_read ? spec.thresholds.emplace_back() : spec.floor) = ReadX14Cfvo(cfvo);
    floor_read = true;
  }
  spec.custom_icons = ReadX14CfIcons(x14_icon_set);
  return spec;
}

void normalize_cf_dxf_ids(std::vector<cf::ConditionalFormat>& formats, std::size_t dxf_count) {
  for (cf::ConditionalFormat& cfmt : formats) {
    for (cf::CFRule& rule : cfmt.rules) {
      if (!rule.dxf_id.has_value() || static_cast<std::size_t>(*rule.dxf_id) < dxf_count) {
        continue;
      }
      StructuredLog("io.cf.dxf_id_unresolved")
          .field("dxf_id", static_cast<std::int64_t>(*rule.dxf_id))
          .field("dxf_count", static_cast<std::int64_t>(dxf_count))
          .warn();
      rule.dxf_id.reset();
    }
  }
}

}  // namespace formulon::io
