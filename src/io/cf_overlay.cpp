//
// Implementation of the x14 conditional-formatting overlay
// reconciliation declared in `cf_overlay.h`. Operates purely on the raw
// `<extLst>` string: parse, prune, re-serialise. pugixml is
// non-validating and namespace-unaware, so the undeclared `x14:` / `xm:`
// prefixes inside the captured fragment parse as plain element names —
// the same convention `cf_reader.cpp` relies on.

#include "io/cf_overlay.h"

#include <algorithm>
#include <charconv>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <system_error>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cf/cf_rule_traits.h"
#include "cf/cf_x14_id.h"
#include "io/cf_reader.h"
#include "io/cf_writer.h"
#include "io/ooxml_defs.h"
#include "io/sqref_text.h"
#include "io/xlsb/cf_records.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon::io {
namespace {

// Calls `fn(formattings)` for every <x14:conditionalFormattings> under an
// <ext> of `ext_lst`, in document order.
template <typename Fn>
void ForEachX14Formattings(const pugi::xml_node& ext_lst, Fn&& fn) {
  for (pugi::xml_node ext = ext_lst.child("ext"); ext; ext = ext.next_sibling("ext")) {
    for (pugi::xml_node formattings = ext.child("x14:conditionalFormattings"); formattings;
         formattings = formattings.next_sibling("x14:conditionalFormattings")) {
      fn(formattings);
    }
  }
}

// Calls `fn(block)` for every <x14:conditionalFormatting> of `ext_lst`.
template <typename Fn>
void ForEachX14Block(const pugi::xml_node& ext_lst, Fn&& fn) {
  ForEachX14Formattings(ext_lst, [&fn](const pugi::xml_node& formattings) {
    for (pugi::xml_node block = formattings.child("x14:conditionalFormatting"); block;
         block = block.next_sibling("x14:conditionalFormatting")) {
      fn(block);
    }
  });
}

/// Predicate of `RemoveMatchingChildren`; `ctx` is passed through untouched.
using ChildPredicate = bool (*)(const void* ctx, const pugi::xml_node& child);

/// Collects the children of `parent` named `name` for which `doomed`
/// returns true (every one when `doomed` is null), then removes them.
/// Two-phase so removal never races the sibling iteration.
bool RemoveMatchingChildren(pugi::xml_node parent, const char* name, ChildPredicate doomed, const void* ctx) {
  std::vector<pugi::xml_node> victims;
  for (pugi::xml_node child = parent.child(name); child; child = child.next_sibling(name)) {
    if (doomed == nullptr || doomed(ctx, child)) {
      victims.push_back(child);
    }
  }
  for (const pugi::xml_node& victim : victims) {
    parent.remove_child(victim);
  }
  return !victims.empty();
}

/// URI of the worksheet-level `<ext>` that carries the x14
/// conditional-formatting overlay, and the x14 namespace, both fixed
/// constants Excel matches literally.
constexpr const char* kWorksheetCfExtUri = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

/// Collects every id already claimed by an `<x14:cfRule>` anywhere under
/// `ext_lst`, at any nesting depth, so a rebuilt entry can be recognised
/// as a duplicate no matter which `<ext>` block holds the original.
/// `payloads` gets the ids of those without a priority, a legacy rule's payload.
void CollectClaimedRuleIds(const pugi::xml_node& node, std::unordered_set<std::string>* out,
                           std::unordered_set<std::string>* payloads) {
  node.find_node([out, payloads](const pugi::xml_node& child) {
    if (child.type() == pugi::node_element && std::string_view(child.name()) == "x14:cfRule") {
      if (const char* id = child.attribute("id").value(); id[0] != '\0') {
        out->insert(id);
        if (!child.attribute("priority")) {
          payloads->insert(id);
        }
      }
    }
    return false;
  });
}

/// Attributes and colour children of `<x14:dataBar>` the model owns.
constexpr std::string_view kModelledBarAttributes[] = {"minLength",
                                                       "maxLength",
                                                       "gradient",
                                                       "border",
                                                       "negativeBarColorSameAsPositive",
                                                       "negativeBarBorderColorSameAsPositive",
                                                       "axisPosition",
                                                       "direction"};
constexpr std::string_view kModelledBarColors[] = {"x14:borderColor", "x14:negativeFillColor",
                                                   "x14:negativeBorderColor", "x14:axisColor"};

template <std::size_t N>
bool Contains(const std::string_view (&names)[N], std::string_view name) {
  for (std::string_view n : names) {
    if (n == name) {
      return true;
    }
  }
  return false;
}

/// True when `a` and `b` agree on every setting `<x14:dataBar>` carries.
bool SameX14BarSettings(const cf::DataBarSpec& a, const cf::DataBarSpec& b) {
  return a.min_length_pct == b.min_length_pct && a.max_length_pct == b.max_length_pct && a.gradient == b.gradient &&
         a.axis_position == b.axis_position && a.direction == b.direction && a.axis_color == b.axis_color &&
         a.negative_fill == b.negative_fill && a.border == b.border && a.negative_border == b.negative_border;
}

/// Spells a captured block's `xm:sqref` as the writer spells one, whole
/// columns and rows by their corners, as Excel saves every x14 sqref.
bool SpellSqrefByCorners(const pugi::xml_node& block) {
  pugi::xml_node node = block.child("xm:sqref");
  std::vector<MergeRange> ranges;
  if (!node || !parse_sqref_text(node.text().get(), ranges) || ranges.empty()) {
    return false;
  }
  const std::string text = format_sqref_text(ranges);
  if (text == node.text().get()) {
    return false;
  }
  node.text().set(text.c_str());
  return true;
}

/// Rewrites the model-owned attributes and colours of a captured
/// `<x14:dataBar>` from `bar`, keeping its thresholds and any
/// child this engine does not model.
void PatchX14DataBar(pugi::xml_node captured, const cf::DataBarSpec& bar, ExcelHost host) {
  pugi::xml_document built_doc;
  const std::string built_xml = build_x14_data_bar_element(bar, host);
  if (!built_doc.load_string(built_xml.c_str())) {
    return;
  }
  const pugi::xml_node built = built_doc.child("x14:dataBar");
  for (pugi::xml_attribute attr = captured.first_attribute(); attr;) {
    const pugi::xml_attribute next = attr.next_attribute();
    if (Contains(kModelledBarAttributes, attr.name())) {
      captured.remove_attribute(attr);
    }
    attr = next;
  }
  for (pugi::xml_attribute attr = built.first_attribute(); attr; attr = attr.next_attribute()) {
    captured.append_attribute(attr.name()) = attr.value();
  }
  for (std::string_view color : kModelledBarColors) {
    RemoveMatchingChildren(captured, std::string(color).c_str(), nullptr, nullptr);
  }
  pugi::xml_node anchor;
  for (pugi::xml_node cfvo = captured.child("x14:cfvo"); cfvo; cfvo = cfvo.next_sibling("x14:cfvo")) {
    anchor = cfvo;
  }
  for (pugi::xml_node color = built.first_child(); color; color = color.next_sibling()) {
    if (Contains(kModelledBarColors, color.name())) {
      anchor = anchor ? captured.insert_copy_after(color, anchor) : captured.prepend_copy(color);
    }
  }
}

/// True when `a` and `b` state the same threshold.
bool SameCfvo(const cf::CfValueObject& a, const cf::CfValueObject& b) {
  return a.type == b.type && a.value == b.value && a.gte == b.gte;
}

/// Replaces each threshold of a captured `<x14:dataBar>` that no longer states the model's.
/// Returns whether anything changed.
bool PatchX14BarThresholds(pugi::xml_node captured, const cf::DataBarSpec& bar, ExcelHost host) {
  pugi::xml_document built_doc;
  const std::string built_xml = build_x14_data_bar_element(bar, host);
  if (!built_doc.load_string(built_xml.c_str())) {
    return false;
  }
  bool changed = false;
  const cf::CfValueObject* const model[] = {&bar.min, &bar.max};
  pugi::xml_node built = built_doc.child("x14:dataBar").child("x14:cfvo");
  std::size_t slot = 0;
  for (pugi::xml_node kept = captured.child("x14:cfvo"); kept && built && slot < 2U;
       built = built.next_sibling("x14:cfvo"), ++slot) {
    const pugi::xml_node next = kept.next_sibling("x14:cfvo");
    if (!SameCfvo(read_x14_cfvo(kept), *model[slot])) {
      captured.insert_copy_before(built, kept);
      captured.remove_child(kept);
      changed = true;
    }
    kept = next;
  }
  return changed;
}

/// True when `a` and `b` state the same icon set: name, flags, thresholds and custom icons.
bool SameX14IconSet(const cf::IconSetSpec& a, const cf::IconSetSpec& b) {
  if (a.name != b.name || a.reverse != b.reverse || a.show_value != b.show_value || a.percent != b.percent ||
      !SameCfvo(a.floor, b.floor) || a.thresholds.size() != b.thresholds.size() ||
      a.custom_icons.size() != b.custom_icons.size()) {
    return false;
  }
  for (std::size_t i = 0; i < a.thresholds.size(); ++i) {
    if (!SameCfvo(a.thresholds[i], b.thresholds[i])) {
      return false;
    }
  }
  for (std::size_t i = 0; i < a.custom_icons.size(); ++i) {
    if (a.custom_icons[i].icon_set != b.custom_icons[i].icon_set ||
        a.custom_icons[i].icon_id != b.custom_icons[i].icon_id) {
      return false;
    }
  }
  return true;
}

/// Brings a captured `<x14:iconSet>` in line with the model: rebuilt from the
/// model when any setting, threshold or custom icon differs; with no custom
/// icons left and nothing else changed, only its `custom` flag and
/// `<x14:cfIcon>` children go. Returns whether anything changed.
bool PatchX14IconSet(pugi::xml_node x14_rule, const cf::IconSetSpec& spec, ExcelHost host,
                     const parser::ExternalBookIndexer* indexer) {
  pugi::xml_node captured = x14_rule.child("x14:iconSet");
  if (!captured) {
    return false;
  }
  cf::IconSetSpec kept = read_x14_icon_set(captured);
  if (SameX14IconSet(kept, spec)) {
    return false;
  }
  kept.custom_icons.clear();
  if (spec.custom_icons.empty() && SameX14IconSet(kept, spec)) {
    captured.remove_attribute("custom");
    RemoveMatchingChildren(captured, "x14:cfIcon", nullptr, nullptr);
    return true;
  }
  pugi::xml_document built_doc;
  const std::string built_xml = build_x14_icon_set_element(spec, host, indexer);
  if (!built_doc.load_string(built_xml.c_str())) {
    return false;
  }
  x14_rule.insert_copy_before(built_doc.child("x14:iconSet"), captured);
  x14_rule.remove_child(captured);
  return true;
}

/// Drops the containers a rule removal hollowed out, innermost first:
/// `<x14:conditionalFormatting>` with no `<x14:cfRule>` left, then
/// `<x14:conditionalFormattings>` with no block left, then `<ext>` elements
/// with no element payload at all.
void PruneHollowCfContainers(const pugi::xml_node& ext_lst) {
  ForEachX14Formattings(ext_lst, [](const pugi::xml_node& formattings) {
    const auto match = [](const pugi::xml_node& block) { return !block.child("x14:cfRule"); };
    RemoveMatchingChildren(
        formattings, "x14:conditionalFormatting",
        [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
  });
  for (pugi::xml_node ext = ext_lst.child("ext"); ext; ext = ext.next_sibling("ext")) {
    const auto match = [](const pugi::xml_node& formattings) { return !has_element_child(formattings); };
    RemoveMatchingChildren(
        ext, "x14:conditionalFormattings",
        [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
  }
  const auto match = [](const pugi::xml_node& ext) { return !has_element_child(ext); };
  RemoveMatchingChildren(
      ext_lst, "ext",
      [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
}

}  // namespace

std::string merge_x14_cf_entries(const std::string& ext_lst_xml, const std::vector<cf::ConditionalFormat>& formats,
                                 ExcelHost host, const parser::ExternalBookIndexer* indexer,
                                 const CfSheetContext& sheet) {
  if (formats.empty()) {
    return ext_lst_xml;
  }
  pugi::xml_document doc;
  pugi::xml_node ext_lst;
  if (ext_lst_xml.empty()) {
    ext_lst = doc.append_child("extLst");
  } else {
    if (!doc.load_string(ext_lst_xml.c_str())) {
      return ext_lst_xml;
    }
    ext_lst = doc.child("extLst");
    if (!ext_lst) {
      return ext_lst_xml;
    }
  }
  std::unordered_set<std::string> claimed;
  std::unordered_set<std::string> claimed_payloads;
  CollectClaimedRuleIds(ext_lst, &claimed, &claimed_payloads);

  const std::string entries = build_x14_cf_overlay_entries(formats, host, indexer, sheet, claimed);
  std::unordered_map<std::string, const cf::DataBarSpec*> model_bars;
  std::unordered_map<std::string, const cf::IconSetSpec*> model_icon_sets;
  std::unordered_set<std::string> whole_ids;
  std::unordered_set<std::string> legacy_ids;
  for (const cf::ConditionalFormat& format : formats) {
    for (const cf::CFRule& rule : format.rules) {
      if (!rule.id.empty()) {
        (cf::rule_is_x14_only(rule, sheet.sheet_name, sheet.sheet_names) ? whole_ids : legacy_ids).insert(rule.id);
      }
      if (!rule.id.empty() && rule.data_bar.has_value()) {
        model_bars.emplace(rule.id, &*rule.data_bar);
      }
      if (!rule.id.empty() && rule.icon_set.has_value()) {
        model_icon_sets.emplace(rule.id, &*rule.icon_set);
      }
    }
  }
  if (entries.empty() && (ext_lst_xml.empty() || (model_bars.empty() && model_icon_sets.empty() &&
                                                  ext_lst_xml.find("xm:sqref") == std::string::npos))) {
    return ext_lst_xml;
  }

  // The entries arrive as a bare sibling sequence; give them a root so
  // pugixml will parse more than the first one.
  pugi::xml_document entries_doc;
  const std::string wrapped = "<entries>" + entries + "</entries>";
  if (!entries_doc.load_string(wrapped.c_str())) {
    return ext_lst_xml;
  }

  // A captured data bar whose settings no longer decode to the model's is
  // rewritten from the model: the model is the source of truth after load.
  bool changed = false;
  ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
    changed |= SpellSqrefByCorners(block);
    for (pugi::xml_node rule = block.child("x14:cfRule"); rule; rule = rule.next_sibling("x14:cfRule")) {
      if (const auto icons = model_icon_sets.find(rule.attribute("id").value()); icons != model_icon_sets.end()) {
        changed |= PatchX14IconSet(rule, *icons->second, host, indexer);
        continue;
      }
      const auto it = model_bars.find(rule.attribute("id").value());
      const pugi::xml_node bar = rule.child("x14:dataBar");
      if (it == model_bars.end() || !bar) {
        continue;
      }
      cf::DataBarSpec decoded = *it->second;
      apply_x14_data_bar_overlay(bar, &decoded);
      if (!SameX14BarSettings(decoded, *it->second)) {
        PatchX14DataBar(bar, *it->second, host);
        changed = true;
      }
      changed |= PatchX14BarThresholds(bar, *it->second, host);
    }
  });

  // A payload whose legacy rule the model now writes whole goes; the whole rule replaces it.
  std::unordered_set<std::string> orphaned;
  for (const std::string& id : whole_ids) {
    if (claimed_payloads.count(id) != 0U && legacy_ids.count(id) == 0U) {
      orphaned.insert(id);
    }
  }
  if (!orphaned.empty()) {
    ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
      const auto match = [&](const pugi::xml_node& rule) {
        return !rule.attribute("priority") && orphaned.count(rule.attribute("id").value()) != 0U;
      };
      changed |= RemoveMatchingChildren(
          block, "x14:cfRule",
          [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
    });
    PruneHollowCfContainers(ext_lst);
    for (const std::string& id : orphaned) {
      claimed_payloads.erase(id);
    }
  }

  pugi::xml_node formattings;
  // Rebuilt entries go ahead of the captured ones, as Excel orders a rule
  // stored in the extension alone before the data-bar payloads.
  pugi::xml_node last_inserted;
  for (pugi::xml_node entry = entries_doc.child("entries").first_child(); entry; entry = entry.next_sibling()) {
    const char* id = entry.child("x14:cfRule").attribute("id").value();
    // Rules written whole may share an id with each other or a captured x14-only rule (Excel saves that state);
    // a legacy rule's payload is written once.
    if (id[0] == '\0' || (whole_ids.count(id) != 0U ? claimed_payloads.count(id) != 0U : !claimed.insert(id).second)) {
      continue;
    }
    if (!formattings) {
      for (pugi::xml_node ext = ext_lst.child("ext"); ext && !formattings; ext = ext.next_sibling("ext")) {
        formattings = ext.child("x14:conditionalFormattings");
      }
    }
    if (!formattings) {
      // Excel writes the conditional-formatting extension first.
      pugi::xml_node ext = ext_lst.prepend_child("ext");
      ext.append_attribute("uri") = kWorksheetCfExtUri;
      ext.append_attribute("xmlns:x14") = kNsX14.data();
      formattings = ext.append_child("x14:conditionalFormattings");
    }
    last_inserted =
        last_inserted ? formattings.insert_copy_after(entry, last_inserted) : formattings.prepend_copy(entry);
    changed = true;
  }

  if (!changed) {
    // Nothing new: hand the original bytes back untouched rather than
    // re-serialising a document that only round-tripped through pugixml.
    return ext_lst_xml;
  }
  return raw_xml(ext_lst);
}

std::string strip_x14_cf_rules(const std::string& ext_lst_xml, const std::vector<std::size_t>& adopted) {
  if (ext_lst_xml.empty() || adopted.empty()) {
    return ext_lst_xml;
  }
  pugi::xml_document doc;
  const pugi::xml_parse_result rc = doc.load_string(ext_lst_xml.c_str());
  const pugi::xml_node ext_lst = doc.child("extLst");
  if (!rc || !ext_lst) {
    return ext_lst_xml;
  }
  bool changed = false;
  std::size_t position = 0;
  auto pending = adopted.begin();
  ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
    const auto match = [&](const pugi::xml_node&) {
      const bool doomed = pending != adopted.end() && *pending == position;
      pending += doomed ? 1 : 0;
      ++position;
      return doomed;
    };
    changed |= RemoveMatchingChildren(
        block, "x14:cfRule",
        [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
  });
  if (!changed) {
    return ext_lst_xml;
  }
  PruneHollowCfContainers(ext_lst);
  if (!has_element_child(ext_lst)) {
    return std::string();
  }
  return raw_xml(ext_lst);
}

namespace {

/// Reads the integer `priority` attribute of `rule`; false when it is not one.
bool ReadX14Priority(const pugi::xml_attribute& attr, std::int32_t* out) {
  const std::string_view text(attr.value());
  const auto [end, ec] = std::from_chars(text.data(), text.data() + text.size(), *out);
  return ec == std::errc() && end == text.data() + text.size();
}

}  // namespace

std::unordered_set<std::string> x14_cf_rule_ids(const std::string& ext_lst_xml) {
  std::unordered_set<std::string> ids;
  pugi::xml_document doc;
  if (!ext_lst_xml.empty() && doc.load_string(ext_lst_xml.c_str())) {
    std::unordered_set<std::string> payloads;
    CollectClaimedRuleIds(doc, &ids, &payloads);
  }
  return ids;
}

std::optional<std::vector<std::int64_t>> x14_cf_priorities(const std::string& ext_lst_xml) {
  std::vector<std::int64_t> out;
  if (ext_lst_xml.empty()) {
    return out;
  }
  pugi::xml_document doc;
  const pugi::xml_parse_result rc = doc.load_string(ext_lst_xml.c_str());
  const pugi::xml_node ext_lst = doc.child("extLst");
  if (!rc || !ext_lst) {
    return std::nullopt;
  }
  bool ok = true;
  ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
    for (pugi::xml_node rule = block.child("x14:cfRule"); rule; rule = rule.next_sibling("x14:cfRule")) {
      const pugi::xml_attribute attr = rule.attribute("priority");
      std::int32_t priority = 0;
      if (!attr) {
        continue;
      }
      if (!ReadX14Priority(attr, &priority)) {
        ok = false;
        continue;
      }
      out.push_back(priority);
    }
  });
  if (!ok) {
    return std::nullopt;
  }
  return out;
}

std::optional<std::int32_t> max_x14_cf_priority(const std::string& ext_lst_xml) {
  const std::optional<std::vector<std::int64_t>> priorities = x14_cf_priorities(ext_lst_xml);
  if (!priorities.has_value()) {
    return std::nullopt;
  }
  std::int64_t max = 0;
  for (const std::int64_t priority : *priorities) {
    max = std::max(max, priority);
  }
  return static_cast<std::int32_t>(max);
}

std::int32_t retained_cf_priority(const Workbook& wb, std::size_t sheet_index) {
  std::int32_t highest = max_x14_cf_priority(wb.sheet(sheet_index).ext_lst_xml()).value_or(0);
  std::int64_t tail = 0;
  if (xlsb::retained_cf_priority_max(wb, sheet_index, &tail) && tail > highest) {
    highest = static_cast<std::int32_t>(std::min<std::int64_t>(tail, std::numeric_limits<std::int32_t>::max()));
  }
  return highest;
}

std::optional<std::string> remap_x14_cf_priorities(const std::string& ext_lst_xml,
                                                   const std::function<std::int64_t(std::int64_t)>& map) {
  if (ext_lst_xml.empty()) {
    return ext_lst_xml;
  }
  pugi::xml_document doc;
  const pugi::xml_parse_result rc = doc.load_string(ext_lst_xml.c_str());
  const pugi::xml_node ext_lst = doc.child("extLst");
  if (!rc || !ext_lst) {
    return std::nullopt;
  }
  // Every changed priority is checked before any is written.
  std::vector<std::pair<pugi::xml_attribute, std::int64_t>> changes;
  bool ok = true;
  ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
    for (pugi::xml_node rule = block.child("x14:cfRule"); rule; rule = rule.next_sibling("x14:cfRule")) {
      const pugi::xml_attribute attr = rule.attribute("priority");
      std::int32_t priority = 0;
      if (!attr) {
        continue;
      }
      if (!ReadX14Priority(attr, &priority)) {
        ok = false;
        continue;
      }
      const std::int64_t mapped = map(priority);
      if (mapped == priority) {
        continue;
      }
      if (mapped < 1 || mapped > std::numeric_limits<std::int32_t>::max()) {
        ok = false;
        continue;
      }
      changes.emplace_back(attr, mapped);
    }
  });
  if (!ok) {
    return std::nullopt;
  }
  if (changes.empty()) {
    return ext_lst_xml;
  }
  for (auto& [attr, mapped] : changes) {
    attr.set_value(std::to_string(mapped).c_str());
  }
  return raw_xml(ext_lst);
}

std::optional<std::string> shift_x14_cf_priorities(const std::string& ext_lst_xml, std::int32_t from) {
  return remap_x14_cf_priorities(ext_lst_xml,
                                 [from](std::int64_t priority) { return priority >= from ? priority + 1 : priority; });
}

std::string upper_x14_cf_rule_ids(const std::string& ext_lst_xml) {
  if (ext_lst_xml.empty()) {
    return ext_lst_xml;
  }
  pugi::xml_document doc;
  const pugi::xml_parse_result rc = doc.load_string(ext_lst_xml.c_str());
  const pugi::xml_node ext_lst = doc.child("extLst");
  if (!rc || !ext_lst) {
    return ext_lst_xml;
  }
  bool changed = false;
  ForEachX14Block(ext_lst, [&changed](const pugi::xml_node& block) {
    for (pugi::xml_node rule = block.child("x14:cfRule"); rule; rule = rule.next_sibling("x14:cfRule")) {
      pugi::xml_attribute id = rule.attribute("id");
      const std::string upper = strings::to_ascii_upper(id.value());
      if (id && upper != id.value()) {
        id.set_value(upper.c_str());
        changed = true;
      }
    }
  });
  return changed ? raw_xml(ext_lst) : ext_lst_xml;
}

std::string separate_shared_x14_links(std::vector<cf::ConditionalFormat>& formats, const std::string& ext_lst_xml,
                                      std::size_t sheet_index) {
  const auto link_of = [](const cf::CFRule& rule) { return "<x14:id>" + rule.id + "</x14:id>"; };
  std::vector<cf::CFRule*> linked;
  std::unordered_map<std::string, std::size_t> holders;
  std::unordered_set<std::string> used;
  for (cf::ConditionalFormat& format : formats) {
    for (cf::CFRule& rule : format.rules) {
      if (rule.id.empty()) {
        continue;
      }
      used.insert(rule.id);
      if ((rule.data_bar.has_value() || rule.icon_set.has_value()) && rule.ext_lst_raw.has_value() &&
          rule.ext_lst_raw->find(link_of(rule)) != std::string::npos) {
        linked.push_back(&rule);
        ++holders[rule.id];
      }
    }
  }
  const bool shared = std::any_of(holders.begin(), holders.end(), [](const auto& h) { return h.second > 1U; });
  if (!shared) {
    return ext_lst_xml;
  }

  pugi::xml_document doc;
  pugi::xml_node ext_lst;
  if (!ext_lst_xml.empty() && doc.load_string(ext_lst_xml.c_str())) {
    ext_lst = doc.child("extLst");
  }
  if (ext_lst) {
    std::unordered_set<std::string> payloads;
    CollectClaimedRuleIds(ext_lst, &used, &payloads);
  }

  // Fresh ids per shared id, in the order of the rules that receive them.
  std::unordered_map<std::string, std::vector<std::string>> fresh;
  for (cf::CFRule* rule : linked) {
    if (holders[rule->id] <= 1U) {
      continue;
    }
    --holders[rule->id];
    const std::uint32_t ordinal = rule->priority > 0 ? static_cast<std::uint32_t>(rule->priority) : 0U;
    std::string id = cf::x14_rule_id(sheet_index, ordinal, used);
    used.insert(id);
    fresh[rule->id].push_back(id);
    const std::string old_link = link_of(*rule);
    rule->ext_lst_raw->replace(rule->ext_lst_raw->find(old_link), old_link.size(), "<x14:id>" + id + "</x14:id>");
    rule->id = std::move(id);
  }
  if (!ext_lst) {
    return ext_lst_xml;
  }

  std::unordered_map<std::string, std::size_t> renamed;
  bool changed = false;
  ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
    for (pugi::xml_node rule = block.child("x14:cfRule"); rule; rule = rule.next_sibling("x14:cfRule")) {
      const auto it = fresh.find(rule.attribute("id").value());
      if (it == fresh.end() || rule.attribute("priority")) {
        continue;
      }
      std::size_t& next = renamed[it->first];
      if (next < it->second.size()) {
        rule.attribute("id").set_value(it->second[next++].c_str());
        changed = true;
      }
    }
  });
  return changed ? raw_xml(ext_lst) : ext_lst_xml;
}

std::string reconcile_x14_cf_overlay(const std::string& ext_lst_xml,
                                     const std::vector<cf::ConditionalFormat>& formats) {
  if (ext_lst_xml.empty()) {
    return std::string();
  }

  std::unordered_set<std::string> surviving_ids;
  for (const auto& block : formats) {
    for (const auto& rule : block.rules) {
      if (!rule.id.empty()) {
        surviving_ids.insert(rule.id);
      }
    }
  }

  pugi::xml_document doc;
  const pugi::xml_parse_result rc = doc.load_string(ext_lst_xml.c_str());
  const pugi::xml_node ext_lst = doc.child("extLst");
  if (!rc || !ext_lst) {
    // Unparseable or unexpected shape: the ids the overlay references
    // cannot be enumerated, so surgical pruning is impossible. Drop the
    // whole overlay rather than re-emit bytes that may reference a rule
    // the mutation just removed.
    return std::string();
  }

  // Pass 1: drop every id-bearing <x14:cfRule> whose id no longer exists
  // in the model. Rules without an id have no legacy counterpart to
  // dangle against and are kept.
  bool changed = false;
  ForEachX14Block(ext_lst, [&](const pugi::xml_node& block) {
    const auto match = [&surviving_ids](const pugi::xml_node& rule) {
      const char* id = rule.attribute("id").value();
      return id[0] != '\0' && surviving_ids.count(id) == 0U && x14_cf_rule_model_can_hold(rule);
    };
    changed |= RemoveMatchingChildren(
        block, "x14:cfRule",
        [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
  });

  if (!changed) {
    // Nothing was pruned; hand the original bytes back untouched so an
    // unrelated mutation cannot perturb the overlay's serialisation.
    return ext_lst_xml;
  }

  // Pass 2: prune containers hollowed out by the rule removal.
  PruneHollowCfContainers(ext_lst);

  if (!has_element_child(ext_lst)) {
    return std::string();
  }
  return raw_xml(ext_lst);
}

std::string place_x14_cf_rule(const std::string& ext_lst_xml, std::string_view id,
                              const std::vector<cf::CFCellRange>& sqref) {
  if (ext_lst_xml.empty() || id.empty() || sqref.empty()) {
    return ext_lst_xml;
  }
  pugi::xml_document doc;
  if (!doc.load_string(ext_lst_xml.c_str()) || !doc.child("extLst")) {
    return ext_lst_xml;
  }
  pugi::xml_node owner;
  pugi::xml_node moved;
  ForEachX14Block(doc.child("extLst"), [&](const pugi::xml_node& block) {
    for (pugi::xml_node rule = block.child("x14:cfRule"); rule && !moved; rule = rule.next_sibling("x14:cfRule")) {
      if (id == rule.attribute("id").value()) {
        owner = block;
        moved = rule;
      }
    }
  });
  const std::string text = format_sqref_text(cf::merge_ranges_of(sqref));
  if (!moved || text == owner.child("xm:sqref").text().get()) {
    return ext_lst_xml;
  }
  if (moved.next_sibling("x14:cfRule") || moved.previous_sibling("x14:cfRule")) {
    pugi::xml_node own = owner.parent().insert_copy_after(owner, owner);
    const auto match = [id](const pugi::xml_node& rule) { return id != rule.attribute("id").value(); };
    RemoveMatchingChildren(
        own, "x14:cfRule",
        [](const void* c, const pugi::xml_node& n) { return (*static_cast<const decltype(match)*>(c))(n); }, &match);
    owner.remove_child(moved);
    owner = own;
  }
  owner.child("xm:sqref").text().set(text.c_str());
  return raw_xml(doc.child("extLst"));
}

}  // namespace formulon::io
