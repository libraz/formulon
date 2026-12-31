//
// Out-of-line implementation of `Sheet` cloning: the member copy rules, the
// copy constructor, and `clone_as`.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "cell.h"
#include "cf/cf_types.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_spill_table.h"
#include "utils/derived_guid.h"
#include "value.h"

namespace formulon {

namespace {

/// Copies `src` into the fresh slot `dst`. A Text value viewing the cell's
/// own buffer is re-pointed at the copy's buffer; any other view (a shared
/// string) is kept as is. The copy keeps no parsed tree.
void clone_cell(const Cell& src, Cell& dst) {
  dst.formula_text = src.formula_text;
  dst.cached_value = src.cached_value;
  if (src.cached_text_owned != nullptr) {
    dst.cached_text_owned = std::make_unique<std::string>(*src.cached_text_owned);
    if (src.cached_value.is_text() && src.cached_value.as_text().data() == src.cached_text_owned->data()) {
      dst.cached_value = Value::text(*dst.cached_text_owned);
    }
  }
  if (src.text_runs != nullptr) {
    dst.text_runs = std::make_unique<CellTextRuns>(*src.text_runs);
  }
  dst.xf_index = src.xf_index;
  dst.phonetic_props = src.phonetic_props;
  dst.dynamic_array = src.dynamic_array;
  dst.has_explicit_xf = src.has_explicit_xf;
  dst.show_phonetic = src.show_phonetic;
  dst.phonetic_present = src.phonetic_present;
  dst.shared_formula_member = src.shared_formula_member;
  dst.uncalculated_since_entry = src.uncalculated_since_entry;
  dst.array_block_cols = src.array_block_cols;
  dst.array_block_rows = src.array_block_rows;
}

/// `derived_guid(guid, salt)`, keeping an absent (empty) GUID absent.
void rederive_guid(std::string& guid, std::string_view salt) {
  if (!guid.empty()) {
    guid = derived_guid(guid, salt);
  }
}

/// Removes the `codeName` attribute from the start tag of a raw `<sheetPr>`.
void strip_code_name(std::string& sheet_pr_xml) {
  constexpr std::string_view kAttr = "codeName=";
  const std::size_t tag_end = sheet_pr_xml.find('>');
  for (std::size_t at = sheet_pr_xml.find(kAttr); at != std::string::npos && at < tag_end;
       at = sheet_pr_xml.find(kAttr, at + 1U)) {
    const char before = at > 0U ? sheet_pr_xml[at - 1U] : '\0';
    if (before != ' ' && before != '\t' && before != '\n' && before != '\r') {
      continue;
    }
    const std::size_t value = at + kAttr.size();
    if (value >= sheet_pr_xml.size() || (sheet_pr_xml[value] != '"' && sheet_pr_xml[value] != '\'')) {
      continue;
    }
    const std::size_t close = sheet_pr_xml.find(sheet_pr_xml[value], value + 1U);
    if (close == std::string::npos || close > tag_end) {
      return;
    }
    sheet_pr_xml.erase(at - 1U, close + 1U - (at - 1U));
    return;
  }
}

}  // namespace

namespace sheet_copy {

SpillTablePtr::SpillTablePtr(const SpillTablePtr&) noexcept : std::unique_ptr<SpillTable>() {}

MentionIndexPtr::MentionIndexPtr(const MentionIndexPtr&) noexcept : std::unique_ptr<FormulaMentionIndex>() {}

RowStore::RowStore(const RowStore& other) : std::unordered_map<std::uint32_t, RowCells>() {
  reserve(other.size());
  for (const auto& [row, cells] : other) {
    RowCells& dst = (*this)[row];
    for (const auto& [col, cell] : cells) {
      clone_cell(cell, dst.ensure(col));
    }
    for (const StyleRun& run : cells.runs()) {
      dst.set_runs(run.first, static_cast<std::uint64_t>(run.last) + 1U, run.xf);
    }
  }
}

PivotList::PivotList(const PivotList& other) : std::vector<std::unique_ptr<pivot::PivotTable>>() {
  reserve(other.size());
  for (const std::unique_ptr<pivot::PivotTable>& table : other) {
    push_back(table->clone());
  }
}

}  // namespace sheet_copy

Sheet::Sheet(const Sheet&) = default;

Sheet Sheet::clone_as(std::string name) const {
  Sheet copy = [this] {
    const ReadLock guard(*this);
    return Sheet(*this);
  }();
  copy.name_ = std::move(name);
  const std::string& salt = copy.name_;
  // These name the source's package identity and parts.
  copy.source_sheet_id_ = 0;
  // The copy starts without the spill table, so without its element details.
  copy.spill_element_detail_count_.set(0U);
  copy.drawing_rel_target_.clear();
  copy.next_drawing_id_ = 2;
  copy.comment_vml_path_.clear();

  for (Hyperlink& link : copy.hyperlinks_) {
    link.rid.clear();
  }
  for (CellComment& comment : copy.comments_) {
    rederive_guid(comment.uid, salt);
  }
  // `derived_guid` is a pure function, so a reply's `parent_id` lands on its
  // thread's new id without a lookup table.
  for (ThreadedComment& comment : copy.threaded_comments_) {
    rederive_guid(comment.id, salt);
    rederive_guid(comment.parent_id, salt);
    for (Mention& mention : comment.mentions) {
      rederive_guid(mention.mention_id, salt);
    }
  }
  for (DataValidation& validation : copy.validations_) {
    rederive_attr_guid(validation.extra_attrs, "xr:uid", salt);
  }
  rederive_attr_guid(copy.root_extra_ns_attrs_, "xr:uid", salt);
  copy.view_.tab_selected = false;
  copy.print_settings_.printer_settings_rid.clear();
  strip_code_name(copy.print_settings_.sheet_pr_xml);
  return copy;
}

}  // namespace formulon
