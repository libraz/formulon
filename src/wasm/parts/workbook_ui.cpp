//
// JsWorkbook UI-feature surface: merges, hyperlinks, comments, threaded
// comments and persons, and data-validation rules. Each accessor returns a
// JS-friendly value (`Array<...>` or `null`) so JS callers don't have to
// step through count + getter pairs.

#include <emscripten/val.h>

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "c_api/binding_message.h"
#include "c_api/formulon_c.h"
#include "wasm/parts/embind_common.h"
#include "wasm/parts/workbook.h"

namespace formulon {
namespace wasm {
namespace parts {

// ---- Merges ------------------------------------------------------------

namespace {

// Reads `range` and hands it to `edit`, the remove half of the merge API.
void edit_merge(fm_workbook_t* wb, uint32_t sheet, const emscripten::val& range, const char* operation,
                fm_status_t (*edit)(fm_workbook_t*, std::size_t, const fm_cell_rect_t*)) {
  if (!live(wb)) {
    return;
  }
  JsNarrowNumericReader reader(operation);
  const fm_cell_rect_t m = js_pull_range(range, &reader);
  if (!reader.ok()) {
    return;
  }
  succeeded(edit(wb, sheet, &m));
}

}  // namespace

emscripten::val JsWorkbook::addMerge(uint32_t sheet, emscripten::val range) {
  if (!live()) {
    return emscripten::val::undefined();
  }
  JsNarrowNumericReader reader("Sheet.addMerge");
  const fm_cell_rect_t m = js_pull_range(range, &reader);
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  fm_cell_rect_t stored{};
  if (!succeeded(fm_sheet_add_merge(handle_, sheet, &m, &stored))) {
    return emscripten::val::undefined();
  }
  return cell_rect_to_val(stored);
}

void JsWorkbook::removeMerge(uint32_t sheet, emscripten::val range) {
  edit_merge(handle_, sheet, range, "Sheet.removeMerge", &fm_sheet_remove_merge);
}

void JsWorkbook::removeMergeAt(uint32_t sheet, uint32_t index) {
  succeeded(handle_ != nullptr ? fm_sheet_remove_merge_at(handle_, sheet, index) : kBindingInvalidHandle);
}

void JsWorkbook::clearMerges(uint32_t sheet) {
  succeeded(handle_ != nullptr ? fm_sheet_clear_merges(handle_, sheet) : kBindingInvalidHandle);
}

namespace {

// Reads list element `index` of `sheet` into `*out`; the per-kind half of
// `sheet_list`.
using SheetListItemFn = fm_status_t (*)(const fm_workbook_t*, uint32_t, std::size_t, emscripten::val*);

// Enumerates a per-sheet list through its count / at-index pair into an
// array, stopping at the first failed element read (`undefined` after
// recording it).
emscripten::val sheet_list(const fm_workbook_t* wb, uint32_t sheet,
                           fm_status_t (*count_fn)(const fm_workbook_t*, std::size_t, std::size_t*),
                           SheetListItemFn item_fn) {
  if (!live(wb)) {
    return emscripten::val::undefined();
  }
  std::size_t count = 0;
  if (!succeeded(count_fn(wb, sheet, &count))) {
    return emscripten::val::undefined();
  }
  emscripten::val arr = emscripten::val::array();
  for (std::size_t i = 0; i < count; ++i) {
    emscripten::val item = emscripten::val::undefined();
    if (!succeeded(item_fn(wb, sheet, i, &item))) {
      return emscripten::val::undefined();
    }
    arr.set(i, item);
  }
  return arr;
}

fm_status_t merge_item(const fm_workbook_t* wb, uint32_t sheet, std::size_t index, emscripten::val* out) {
  fm_cell_rect_t m{};
  const fm_status_t rc = fm_sheet_get_merge_at(wb, sheet, index, &m);
  if (rc != 0) {
    return rc;
  }
  *out = cell_rect_to_val(m);
  return 0;
}

fm_status_t circular_reference_item(const fm_workbook_t* wb, uint32_t sheet, std::size_t index, emscripten::val* out) {
  fm_cell_address_t cell{};
  const fm_status_t rc = fm_sheet_get_circular_reference_at(wb, sheet, index, &cell);
  if (rc != 0) {
    return rc;
  }
  emscripten::val item = emscripten::val::object();
  item.set("row", cell.row);
  item.set("col", cell.col);
  *out = item;
  return 0;
}

}  // namespace

emscripten::val JsWorkbook::getMerges(uint32_t sheet) const {
  return sheet_list(handle_, sheet, &fm_sheet_get_merge_count, &merge_item);
}

emscripten::val JsWorkbook::getCircularReferences(uint32_t sheet) const {
  return sheet_list(handle_, sheet, &fm_sheet_get_circular_reference_count, &circular_reference_item);
}

emscripten::val JsWorkbook::getMergesInRange(uint32_t sheet, emscripten::val range) const {
  if (!live()) {
    return emscripten::val::undefined();
  }
  JsNarrowNumericReader reader("Sheet.getMergesInRange");
  const fm_cell_rect_t query = js_pull_range(range, &reader);
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  size_t total = 0;
  fm_status_t rc = fm_sheet_get_merges_in_range(handle_, sheet, &query, nullptr, 0, &total);
  std::vector<fm_cell_rect_t> found(rc == 0 ? total : 0);
  if (rc == 0 && total > 0) {
    size_t written = 0;
    rc = fm_sheet_get_merges_in_range(handle_, sheet, &query, found.data(), total, &written);
    found.resize(rc == 0 ? written : 0);
  }
  if (!succeeded(rc)) {
    return emscripten::val::undefined();
  }
  return cell_rects_to_val(found.data(), found.size());
}

// ---- Comments ----------------------------------------------------------

emscripten::val JsWorkbook::getComment(uint32_t sheet, uint32_t row, uint32_t col) const {
  int32_t present = 0;
  fm_comment_t c = FM_STRUCT_INIT(fm_comment_t);
  const fm_status_t rc =
      handle_ != nullptr ? fm_sheet_get_comment(handle_, sheet, row, col, &present, &c) : kBindingInvalidHandle;
  if (rc != 0 || present == 0) {
    return optional_or_null(rc, present, emscripten::val::null());
  }
  emscripten::val comment = emscripten::val::object();
  js_set_cstr(comment, "text", c.text);
  js_set_cstr_or_null(comment, "author", c.author);
  return optional_or_null(rc, present, comment);
}

namespace {

fm_status_t comment_item(const fm_workbook_t* wb, uint32_t sheet, std::size_t index, emscripten::val* out) {
  fm_comment_t c = FM_STRUCT_INIT(fm_comment_t);
  const fm_status_t rc = fm_sheet_get_comment_at(wb, sheet, index, &c);
  if (rc != 0) {
    return rc;
  }
  emscripten::val cell = emscripten::val::object();
  cell.set("row", c.row);
  cell.set("col", c.col);
  emscripten::val o = emscripten::val::object();
  o.set("cell", cell);
  js_set_cstr(o, "text", c.text);
  js_set_cstr_or_null(o, "author", c.author);
  *out = o;
  return 0;
}

}  // namespace

emscripten::val JsWorkbook::getComments(uint32_t sheet) const {
  return sheet_list(handle_, sheet, &fm_sheet_get_comment_count, &comment_item);
}

void JsWorkbook::setComment(uint32_t sheet, uint32_t row, uint32_t col, emscripten::val comment) {
  if (!live()) {
    return;
  }
  if (comment.isNull()) {
    succeeded(fm_sheet_set_comment(handle_, sheet, row, col, nullptr));
    return;
  }
  JsNarrowNumericReader reader("Sheet.setComment");
  if (!reader.require_object(comment, "comment")) {
    return;
  }
  std::string author;
  fm_comment_t c = FM_STRUCT_INIT(fm_comment_t);
  c.author = reader.optional_string(comment, "author", author, "comment.author");
  const std::string text = reader.required_string(comment, "text", "comment.text");
  c.text = text.c_str();
  if (!reader.ok()) {
    return;
  }
  succeeded(fm_sheet_set_comment(handle_, sheet, row, col, &c));
}

emscripten::val JsWorkbook::getCommentVisible(uint32_t sheet, uint32_t row, uint32_t col) const {
  int32_t present = 0;
  int32_t visible = 0;
  const fm_status_t rc = handle_ != nullptr ? fm_sheet_get_comment_visible(handle_, sheet, row, col, &present, &visible)
                                            : kBindingInvalidHandle;
  return optional_or_null(rc, present, rc == 0 ? emscripten::val(visible != 0) : emscripten::val::null());
}

void JsWorkbook::setCommentVisible(uint32_t sheet, uint32_t row, uint32_t col, bool visible) {
  succeeded(handle_ != nullptr ? fm_sheet_set_comment_visible(handle_, sheet, row, col, visible ? 1 : 0)
                               : kBindingInvalidHandle);
}

// ---- Protection records ------------------------------------------------

emscripten::val JsWorkbook::getWorkbookProtection() const {
  fm_workbook_protection_t p = FM_STRUCT_INIT(fm_workbook_protection_t);
  int32_t present = 0;
  if (!succeeded(handle_ != nullptr ? fm_workbook_get_workbook_protection(handle_, &present, &p)
                                    : kBindingInvalidHandle)) {
    return emscripten::val::undefined();
  }
  if (present == 0) {
    return emscripten::val::null();
  }
  emscripten::val protection = emscripten::val::object();
  protection.set("lockStructure", p.lock_structure != 0);
  protection.set("lockWindows", p.lock_windows != 0);
  protection.set("lockRevision", p.lock_revision != 0);
  protection.set("workbookSpinCount", p.workbook_spin_count);
  protection.set("revisionsSpinCount", p.revisions_spin_count);
  js_set_cstr_or_null_fields(protection, {{"workbookLegacyPasswordHash", p.workbook_legacy_password_hash},
                                          {"workbookAlgorithmName", p.workbook_algorithm_name},
                                          {"workbookHashValue", p.workbook_hash_value},
                                          {"workbookSaltValue", p.workbook_salt_value},
                                          {"revisionsLegacyPasswordHash", p.revisions_legacy_password_hash},
                                          {"revisionsAlgorithmName", p.revisions_algorithm_name},
                                          {"revisionsHashValue", p.revisions_hash_value},
                                          {"revisionsSaltValue", p.revisions_salt_value}});
  return protection;
}

void JsWorkbook::setWorkbookProtection(emscripten::val protection) {
  if (!live()) {
    return;
  }
  if (protection.isNull()) {
    succeeded(fm_workbook_set_workbook_protection(handle_, nullptr));
    return;
  }
  JsNarrowNumericReader reader("Workbook.setWorkbookProtection");
  fm_workbook_protection_t p = FM_STRUCT_INIT(fm_workbook_protection_t);
  p.lock_structure = reader.boolean(protection, "lockStructure", false, "protection.lockStructure") ? 1 : 0;
  p.lock_windows = reader.boolean(protection, "lockWindows", false, "protection.lockWindows") ? 1 : 0;
  p.lock_revision = reader.boolean(protection, "lockRevision", false, "protection.lockRevision") ? 1 : 0;
  p.workbook_spin_count = reader.u32(protection, "workbookSpinCount", 0U, "protection.workbookSpinCount");
  p.revisions_spin_count = reader.u32(protection, "revisionsSpinCount", 0U, "protection.revisionsSpinCount");
  std::string text[8];
  p.workbook_legacy_password_hash = reader.optional_string(protection, "workbookLegacyPasswordHash", text[0],
                                                           "protection.workbookLegacyPasswordHash");
  p.workbook_algorithm_name =
      reader.optional_string(protection, "workbookAlgorithmName", text[1], "protection.workbookAlgorithmName");
  p.workbook_hash_value =
      reader.optional_string(protection, "workbookHashValue", text[2], "protection.workbookHashValue");
  p.workbook_salt_value =
      reader.optional_string(protection, "workbookSaltValue", text[3], "protection.workbookSaltValue");
  p.revisions_legacy_password_hash = reader.optional_string(protection, "revisionsLegacyPasswordHash", text[4],
                                                            "protection.revisionsLegacyPasswordHash");
  p.revisions_algorithm_name =
      reader.optional_string(protection, "revisionsAlgorithmName", text[5], "protection.revisionsAlgorithmName");
  p.revisions_hash_value =
      reader.optional_string(protection, "revisionsHashValue", text[6], "protection.revisionsHashValue");
  p.revisions_salt_value =
      reader.optional_string(protection, "revisionsSaltValue", text[7], "protection.revisionsSaltValue");
  if (!reader.ok()) {
    return;
  }
  succeeded(fm_workbook_set_workbook_protection(handle_, &p));
}

namespace {

emscripten::val protected_range_to_val(const fm_protected_range_t& r) {
  emscripten::val o = emscripten::val::object();
  o.set("spinCount", r.spin_count);
  o.set("ranges", cell_rects_to_val(r.ranges, r.range_count));
  js_set_cstr(o, "name", r.name);
  js_set_cstr_or_null(o, "legacyPasswordHash", r.legacy_password_hash);
  js_set_cstr_or_null_fields(o, {{"algorithmName", r.algorithm_name},
                                 {"hashValue", r.hash_value},
                                 {"saltValue", r.salt_value},
                                 {"securityDescriptor", r.security_descriptor}});
  return o;
}

}  // namespace

double JsWorkbook::getProtectedRangeCount(uint32_t sheet) const {
  return js_count(handle_, sheet, &fm_sheet_get_protected_range_count);
}

emscripten::val JsWorkbook::getProtectedRange(uint32_t sheet, emscripten::val protectedRange) const {
  if (!live()) {
    return emscripten::val::undefined();
  }
  fm_protected_range_t r = FM_STRUCT_INIT(fm_protected_range_t);
  if (protectedRange.isString()) {
    const std::string name = protectedRange.as<std::string>();
    int32_t present = 0;
    const fm_status_t rc = fm_sheet_get_protected_range(handle_, sheet, name.c_str(), &present, &r);
    return optional_or_null(rc, present, [&] { return protected_range_to_val(r); });
  }
  JsNarrowNumericReader reader("Sheet.getProtectedRange");
  if (!protectedRange.isNumber()) {
    reader.fail_type("protectedRange", "a number or a string");
  }
  const uint32_t index = reader.u32_value(protectedRange, 0U, "protectedRange");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  if (!succeeded(fm_sheet_get_protected_range_at(handle_, sheet, index, &r))) {
    return emscripten::val::undefined();
  }
  return protected_range_to_val(r);
}

namespace {

// Reads the protected range described by `range` into `*out`, with `text` owning its strings and
// `ranges` its rectangles. False after the reader has recorded its rejection.
bool pull_protected_range(const emscripten::val& range, const char* operation, std::string (&text)[6],
                          std::vector<fm_cell_rect_t>& ranges, fm_protected_range_t* out) {
  JsNarrowNumericReader reader(operation);
  out->spin_count = reader.u32(range, "spinCount", 0U, "input.spinCount");
  text[0] = reader.required_string(range, "name", "input.name");
  out->name = text[0].c_str();
  const emscripten::val ranges_value = reader.value(range, "ranges", "input.ranges");
  if (reader.require_array(ranges_value, "input.ranges")) {
    ranges = js_pull_range_array(ranges_value, "input.ranges", &reader);
  }
  out->ranges = ranges.data();
  out->range_count = ranges.size();
  out->legacy_password_hash = reader.optional_string(range, "legacyPasswordHash", text[1], "input.legacyPasswordHash");
  out->algorithm_name = reader.optional_string(range, "algorithmName", text[2], "input.algorithmName");
  out->hash_value = reader.optional_string(range, "hashValue", text[3], "input.hashValue");
  out->salt_value = reader.optional_string(range, "saltValue", text[4], "input.saltValue");
  out->security_descriptor = reader.optional_string(range, "securityDescriptor", text[5], "input.securityDescriptor");
  return reader.ok();
}

// A `ProtectedRangeRef`: a name, or a position in the sheet's list.
struct ProtectedRangeRef {
  bool is_name = false;
  std::string name;
  uint32_t index = 0;
};

// Reads `ref` (a string or a number) for `reader`'s operation; a bad type or number is left on `reader`.
ProtectedRangeRef read_protected_range_ref(JsNarrowNumericReader& reader, const emscripten::val& ref) {
  ProtectedRangeRef out;
  if (ref.isString()) {
    out.is_name = true;
    out.name = ref.as<std::string>();
    return out;
  }
  if (!ref.isNumber()) {
    reader.fail_type("protectedRange", "a number or a string");
    return out;
  }
  out.index = reader.u32_value(ref, 0U, "protectedRange");
  return out;
}

}  // namespace

emscripten::val JsWorkbook::addProtectedRange(uint32_t sheet, emscripten::val range) {
  if (!live()) {
    return emscripten::val::undefined();
  }
  std::string text[6];
  std::vector<fm_cell_rect_t> ranges;
  fm_protected_range_t r = FM_STRUCT_INIT(fm_protected_range_t);
  if (!pull_protected_range(range, "Sheet.addProtectedRange", text, ranges, &r)) {
    return emscripten::val::undefined();
  }
  const char* name = nullptr;
  if (!succeeded(fm_sheet_add_protected_range(handle_, sheet, &r, &name))) {
    return emscripten::val::undefined();
  }
  return emscripten::val(string_from_cstr(name));
}

void JsWorkbook::updateProtectedRange(uint32_t sheet, emscripten::val protectedRange, emscripten::val range) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.updateProtectedRange");
  const ProtectedRangeRef ref = read_protected_range_ref(reader, protectedRange);
  std::string text[6];
  std::vector<fm_cell_rect_t> ranges;
  fm_protected_range_patch_t p = FM_STRUCT_INIT(fm_protected_range_patch_t);
  js_patch_u32(reader, range, "spinCount", "patch.spinCount", false, &p.spin_count_op, &p.spin_count);
  js_patch_string(reader, range, "name", "patch.name", false, text[0], &p.name_op, &p.name);
  const emscripten::val ranges_value = reader.value(range, "ranges", "patch.ranges");
  if (reader.ok() && js_patch_key(reader, ranges_value, "patch.ranges", false) == JsPatchKey::kSet &&
      reader.require_array(ranges_value, "patch.ranges")) {
    ranges = js_pull_range_array(ranges_value, "patch.ranges", &reader);
    p.ranges_op = FM_PATCH_OP_SET;
    p.ranges = ranges.data();
    p.range_count = ranges.size();
  }
  js_patch_string(reader, range, "legacyPasswordHash", "patch.legacyPasswordHash", true, text[1],
                  &p.legacy_password_hash_op, &p.legacy_password_hash);
  js_patch_string(reader, range, "algorithmName", "patch.algorithmName", true, text[2], &p.algorithm_name_op,
                  &p.algorithm_name);
  js_patch_string(reader, range, "hashValue", "patch.hashValue", true, text[3], &p.hash_value_op, &p.hash_value);
  js_patch_string(reader, range, "saltValue", "patch.saltValue", true, text[4], &p.salt_value_op, &p.salt_value);
  js_patch_string(reader, range, "securityDescriptor", "patch.securityDescriptor", true, text[5],
                  &p.security_descriptor_op, &p.security_descriptor);
  if (!reader.ok()) {
    return;
  }
  succeeded(ref.is_name ? fm_sheet_update_protected_range(handle_, sheet, ref.name.c_str(), &p)
                        : fm_sheet_update_protected_range_at(handle_, sheet, ref.index, &p));
}

void JsWorkbook::removeProtectedRange(uint32_t sheet, emscripten::val protectedRange) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.removeProtectedRange");
  const ProtectedRangeRef ref = read_protected_range_ref(reader, protectedRange);
  if (!reader.ok()) {
    return;
  }
  succeeded(ref.is_name ? fm_sheet_remove_protected_range(handle_, sheet, ref.name.c_str())
                        : fm_sheet_remove_protected_range_at(handle_, sheet, ref.index));
}

// ---- Hyperlinks --------------------------------------------------------

namespace {

/// Reads a `HyperlinkInput` into `hl`; `text` backs the borrowed string views. `link.range` is required: absent or
/// `null` is a type error. `link.target` is required too, `null` included as an in-workbook link. Returns false once
/// `reader` has recorded an error.
bool read_hyperlink(JsNarrowNumericReader& reader, const emscripten::val& link, std::string (&text)[4],
                    fm_hyperlink_t* hl) {
  const emscripten::val target = reader.value(link, "target", "link.target");
  if (reader.ok() && target.isUndefined()) {
    reader.fail_required("link.target");
  }
  // An omitted or `null` string is no stored value.
  hl->target = reader.optional_string(link, "target", text[0], "link.target");
  hl->location = reader.optional_string(link, "location", text[1], "link.location");
  hl->display = reader.optional_string(link, "display", text[2], "link.display");
  hl->tooltip = reader.optional_string(link, "tooltip", text[3], "link.tooltip");
  const emscripten::val range = reader.value(link, "range", "link.range");
  if (!reader.ok()) {
    return false;
  }
  hl->rect = js_pull_range(range, &reader, "link.range");
  return reader.ok();
}

}  // namespace

void JsWorkbook::setHyperlink(uint32_t sheet, emscripten::val link) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.setHyperlink");
  if (!reader.require_object(link, "link")) {
    return;
  }
  std::string text[4];
  fm_hyperlink_t hl = FM_STRUCT_INIT(fm_hyperlink_t);
  if (!read_hyperlink(reader, link, text, &hl)) {
    return;
  }
  succeeded(fm_sheet_set_hyperlink(handle_, sheet, &hl));
}

void JsWorkbook::insertHyperlinkAt(uint32_t sheet, uint32_t index, emscripten::val link) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.insertHyperlinkAt");
  if (!reader.require_object(link, "link")) {
    return;
  }
  std::string text[4];
  fm_hyperlink_t hl = FM_STRUCT_INIT(fm_hyperlink_t);
  if (!read_hyperlink(reader, link, text, &hl)) {
    return;
  }
  succeeded(fm_sheet_insert_hyperlink_at(handle_, sheet, index, &hl));
}

void JsWorkbook::removeHyperlink(uint32_t sheet, emscripten::val range) {
  edit_merge(handle_, sheet, range, "Sheet.removeHyperlink", &fm_sheet_remove_hyperlink);
}

void JsWorkbook::removeHyperlinkAt(uint32_t sheet, uint32_t index) {
  succeeded(handle_ != nullptr ? fm_sheet_remove_hyperlink_at(handle_, sheet, index) : kBindingInvalidHandle);
}

void JsWorkbook::clearHyperlinks(uint32_t sheet) {
  succeeded(handle_ != nullptr ? fm_sheet_clear_hyperlinks(handle_, sheet) : kBindingInvalidHandle);
}

namespace {

emscripten::val hyperlink_to_val(const fm_hyperlink_t& h) {
  emscripten::val item = emscripten::val::object();
  item.set("rect", cell_rect_to_val(h.rect));
  js_set_cstr_or_null_fields(
      item, {{"target", h.target}, {"location", h.location}, {"display", h.display}, {"tooltip", h.tooltip}});
  return item;
}

fm_status_t hyperlink_item(const fm_workbook_t* wb, uint32_t sheet, std::size_t index, emscripten::val* out) {
  fm_hyperlink_t h = FM_STRUCT_INIT(fm_hyperlink_t);
  const fm_status_t rc = fm_sheet_get_hyperlink_at(wb, sheet, index, &h);
  if (rc != 0) {
    return rc;
  }
  *out = hyperlink_to_val(h);
  return 0;
}

}  // namespace

emscripten::val JsWorkbook::getHyperlinks(uint32_t sheet) const {
  return sheet_list(handle_, sheet, &fm_sheet_get_hyperlink_count, &hyperlink_item);
}

emscripten::val JsWorkbook::getHyperlink(uint32_t sheet, uint32_t row, uint32_t col) const {
  fm_hyperlink_t h = FM_STRUCT_INIT(fm_hyperlink_t);
  int32_t present = 0;
  const fm_status_t rc =
      handle_ != nullptr ? fm_sheet_get_hyperlink(handle_, sheet, row, col, &present, &h) : kBindingInvalidHandle;
  return optional_or_null(rc, present, [&] { return hyperlink_to_val(h); });
}

// ---- Data validations --------------------------------------------------

namespace {

emscripten::val validation_to_val(const fm_data_validation_t& v) {
  emscripten::val item = emscripten::val::object();
  js_set_cstr(item, "id", v.id);
  item.set("ranges", cell_rects_to_val(v.ranges, v.range_count));
  item.set("type", v.type);
  item.set("operator", v.op);
  item.set("errorStyle", v.error_style);
  // Getters report a tristate as FALSE or TRUE, never DEFAULT.
  item.set("allowBlank", v.allow_blank == FM_TRISTATE_TRUE);
  item.set("showInputMessage", v.show_input_message == FM_TRISTATE_TRUE);
  item.set("showErrorMessage", v.show_error_message == FM_TRISTATE_TRUE);
  item.set("showInCellDropdown", v.show_in_cell_dropdown == FM_TRISTATE_TRUE);
  js_set_cstr_or_null_fields(item, {{"formula1", v.formula1},
                                    {"formula2", v.formula2},
                                    {"errorTitle", v.error_title},
                                    {"errorMessage", v.error_message},
                                    {"promptTitle", v.prompt_title},
                                    {"promptMessage", v.prompt_message}});
  return item;
}

}  // namespace

double JsWorkbook::getValidationCount(uint32_t sheet) const {
  return js_count(handle_, sheet, &fm_sheet_get_validation_count);
}

emscripten::val JsWorkbook::getValidation(uint32_t sheet, emscripten::val validation) const {
  if (!live()) {
    return emscripten::val::undefined();
  }
  fm_data_validation_t v = FM_STRUCT_INIT(fm_data_validation_t);
  if (validation.isString()) {
    const std::string id = validation.as<std::string>();
    int32_t present = 0;
    const fm_status_t rc = fm_sheet_get_validation(handle_, sheet, id.c_str(), &present, &v);
    return optional_or_null(rc, present, [&] { return validation_to_val(v); });
  }
  JsNarrowNumericReader reader("Sheet.getValidation");
  if (!validation.isNumber()) {
    reader.fail_type("validation", "a number or a string");
  }
  const uint32_t index = reader.u32_value(validation, 0U, "validation");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  if (!succeeded(fm_sheet_get_validation_at(handle_, sheet, index, &v))) {
    return emscripten::val::undefined();
  }
  return validation_to_val(v);
}

emscripten::val JsWorkbook::addValidation(uint32_t sheet, emscripten::val v) {
  if (!live()) {
    return emscripten::val::undefined();
  }
  // Pull every JS field into local storage first; the C ABI receives
  // borrowed `const char*` views that must stay valid until
  // `fm_sheet_add_validation` returns.
  JsNarrowNumericReader reader("Sheet.addValidation");
  const emscripten::val ranges_value = reader.value(v, "ranges", "validation.ranges");
  std::vector<fm_cell_rect_t> ranges_buf;
  if (reader.require_array(ranges_value, "validation.ranges")) {
    ranges_buf = js_pull_range_array(ranges_value, "validation.ranges", &reader);
  }
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  std::string formula1_storage;
  std::string formula2_storage;
  const char* const formula1 = reader.optional_string(v, "formula1", formula1_storage, "validation.formula1");
  const char* const formula2 = reader.optional_string(v, "formula2", formula2_storage, "validation.formula2");
  const std::string error_title = reader.string(v, "errorTitle", "validation.errorTitle");
  const std::string error_message = reader.string(v, "errorMessage", "validation.errorMessage");
  const std::string prompt_title = reader.string(v, "promptTitle", "validation.promptTitle");
  const std::string prompt_message = reader.string(v, "promptMessage", "validation.promptMessage");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }

  fm_data_validation_t dv = FM_STRUCT_INIT(fm_data_validation_t);
  dv.ranges = ranges_buf.empty() ? nullptr : ranges_buf.data();
  dv.range_count = ranges_buf.size();
  dv.type = reader.required_i32(v, "type", "validation.type");
  dv.op = reader.i32(v, "operator", 0, "validation.operator");
  dv.error_style = reader.i32(v, "errorStyle", 0, "validation.errorStyle");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  // An omitted flag takes Excel's dialog default.
  dv.allow_blank = js_tristate(reader, v, "allowBlank", "validation.allowBlank");
  dv.show_input_message = js_tristate(reader, v, "showInputMessage", "validation.showInputMessage");
  dv.show_error_message = js_tristate(reader, v, "showErrorMessage", "validation.showErrorMessage");
  dv.show_in_cell_dropdown = js_tristate(reader, v, "showInCellDropdown", "validation.showInCellDropdown");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  dv.formula1 = formula1;
  dv.formula2 = formula2;
  dv.error_title = error_title.empty() ? nullptr : error_title.c_str();
  dv.error_message = error_message.empty() ? nullptr : error_message.c_str();
  dv.prompt_title = prompt_title.empty() ? nullptr : prompt_title.c_str();
  dv.prompt_message = prompt_message.empty() ? nullptr : prompt_message.c_str();
  const char* out_id = nullptr;
  if (!succeeded(fm_sheet_add_validation(handle_, sheet, &dv, &out_id))) {
    return emscripten::val::undefined();
  }
  return emscripten::val(string_from_cstr(out_id));
}

void JsWorkbook::updateValidation(uint32_t sheet, const std::string& validationId, emscripten::val patch) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.updateValidation");
  fm_data_validation_patch_t p = FM_STRUCT_INIT(fm_data_validation_patch_t);
  std::vector<fm_cell_rect_t> ranges;
  const emscripten::val ranges_value = reader.value(patch, "ranges", "patch.ranges");
  if (reader.ok() && js_patch_key(reader, ranges_value, "patch.ranges", false) == JsPatchKey::kSet &&
      reader.require_array(ranges_value, "patch.ranges")) {
    ranges = js_pull_range_array(ranges_value, "patch.ranges", &reader);
    p.ranges_op = FM_PATCH_OP_SET;
    p.ranges = ranges.data();
    p.range_count = ranges.size();
  }
  js_patch_int(reader, patch, "type", "patch.type", false, &p.type_op, &p.type);
  js_patch_int(reader, patch, "operator", "patch.operator", false, &p.op_op, &p.op);
  js_patch_int(reader, patch, "errorStyle", "patch.errorStyle", false, &p.error_style_op, &p.error_style);
  js_patch_flag(reader, patch, "allowBlank", "patch.allowBlank", &p.allow_blank_op, &p.allow_blank);
  js_patch_flag(reader, patch, "showInputMessage", "patch.showInputMessage", &p.show_input_message_op,
                &p.show_input_message);
  js_patch_flag(reader, patch, "showErrorMessage", "patch.showErrorMessage", &p.show_error_message_op,
                &p.show_error_message);
  js_patch_flag(reader, patch, "showInCellDropdown", "patch.showInCellDropdown", &p.show_in_cell_dropdown_op,
                &p.show_in_cell_dropdown);
  std::string text[6];
  js_patch_string(reader, patch, "formula1", "patch.formula1", true, text[0], &p.formula1_op, &p.formula1);
  js_patch_string(reader, patch, "formula2", "patch.formula2", true, text[1], &p.formula2_op, &p.formula2);
  js_patch_string(reader, patch, "errorTitle", "patch.errorTitle", true, text[2], &p.error_title_op, &p.error_title);
  js_patch_string(reader, patch, "errorMessage", "patch.errorMessage", true, text[3], &p.error_message_op,
                  &p.error_message);
  js_patch_string(reader, patch, "promptTitle", "patch.promptTitle", true, text[4], &p.prompt_title_op,
                  &p.prompt_title);
  js_patch_string(reader, patch, "promptMessage", "patch.promptMessage", true, text[5], &p.prompt_message_op,
                  &p.prompt_message);
  if (!reader.ok()) {
    return;
  }
  succeeded(fm_sheet_update_validation(handle_, sheet, validationId.c_str(), &p));
}

void JsWorkbook::removeValidationAt(uint32_t sheet, const std::string& validationId) {
  succeeded(handle_ != nullptr ? fm_sheet_remove_validation(handle_, sheet, validationId.c_str())
                               : kBindingInvalidHandle);
}

void JsWorkbook::clearValidations(uint32_t sheet) {
  succeeded(handle_ != nullptr ? fm_sheet_clear_validations(handle_, sheet) : kBindingInvalidHandle);
}

// ---- Threaded comments and persons -------------------------------------

namespace {

/// Owns the strings behind a list of `fm_mention_t`.
struct MentionStore {
  std::vector<std::string> person_ids;
  std::vector<std::string> mention_ids;
  std::vector<fm_mention_t> items;
};

void pull_mentions(const emscripten::val& list, MentionStore& st, JsNarrowNumericReader& reader) {
  // An absent list is no mentions; a present one must be an array.
  if (js_value_present(list) && !reader.require_array(list, "mentions")) {
    return;
  }
  const uint32_t n = js_value_present(list) ? reader.length(list, "mentions") : 0U;
  if (!reader.ok()) {
    return;
  }
  st.person_ids.resize(n);
  st.mention_ids.resize(n);
  st.items.resize(n);
  for (uint32_t i = 0; i < n; ++i) {
    if (!reader.ok()) {
      break;
    }
    const std::string element = binding::element_path("mentions", i);
    const emscripten::val m = reader.present_element(list, i, element.c_str());
    if (!reader.require_object(m, element.c_str())) {
      break;
    }
    const auto leaf = [&](const char* key) { return binding::field_path(element, key); };
    st.person_ids[i] = reader.required_string(m, "personId", leaf("personId").c_str());
    // An omitted `mentionId` reaches C as `NULL`, which generates one.
    const char* mention_id = reader.optional_string(m, "mentionId", st.mention_ids[i], leaf("mentionId").c_str());
    const uint32_t start = reader.required_u32(m, "start", leaf("start").c_str());
    const uint32_t end = reader.required_u32(m, "end", leaf("end").c_str());
    st.items[i] = {st.person_ids[i].c_str(), mention_id, start, end, 0U, 0U};
    if (!reader.ok()) {
      break;
    }
  }
}

emscripten::val mention_to_val(const fm_mention_t& m) {
  emscripten::val o = emscripten::val::object();
  o.set("start", m.start);
  o.set("end", m.end);
  js_set_cstr_fields(o, {{"personId", m.person_id}, {"mentionId", m.mention_id}});
  return o;
}

emscripten::val threaded_comment_to_val(const fm_threaded_comment_t& c) {
  emscripten::val o = emscripten::val::object();
  o.set("row", c.row);
  o.set("col", c.col);
  o.set("done", c.done != 0);
  js_set_cstr_fields(o, {{"id", c.id}, {"personId", c.person_id}, {"text", c.text}});
  js_set_cstr_or_null(o, "parentId", c.parent_id);
  js_set_cstr_or_null(o, "created", c.created);
  emscripten::val mentions = emscripten::val::array();
  for (uint32_t i = 0; i < c.mentions_count; ++i) {
    mentions.set(i, mention_to_val(c.mentions[i]));
  }
  o.set("mentions", mentions);
  return o;
}

emscripten::val person_to_val(const fm_person_t& p) {
  emscripten::val o = emscripten::val::object();
  js_set_cstr_fields(o, {{"id", p.id}, {"displayName", p.display_name}});
  js_set_cstr_or_null_fields(o, {{"userId", p.user_id}, {"providerId", p.provider_id}});
  return o;
}

fm_status_t threaded_comment_item(const fm_workbook_t* handle, size_t sheet, size_t index, emscripten::val* out) {
  fm_threaded_comment_t c = FM_STRUCT_INIT(fm_threaded_comment_t);
  const fm_status_t rc = fm_sheet_get_threaded_comment_at(handle, sheet, index, &c);
  if (rc == 0) {
    *out = threaded_comment_to_val(c);
  }
  return rc;
}

// Persons are workbook-scoped; the sheet argument is ignored.
fm_status_t person_count(const fm_workbook_t* handle, size_t, size_t* out) {
  return fm_workbook_get_person_count(handle, out);
}

fm_status_t person_item(const fm_workbook_t* handle, size_t, size_t index, emscripten::val* out) {
  fm_person_t p = FM_STRUCT_INIT(fm_person_t);
  const fm_status_t rc = fm_workbook_get_person_at(handle, index, &p);
  if (rc == 0) {
    *out = person_to_val(p);
  }
  return rc;
}

}  // namespace

emscripten::val JsWorkbook::getThreadedComments(uint32_t sheet) const {
  return js_list_or_undefined(handle_, sheet, &fm_sheet_get_threaded_comment_count, &threaded_comment_item);
}

emscripten::val JsWorkbook::addThreadedComment(uint32_t sheet, emscripten::val comment) {
  if (!live()) {
    return emscripten::val::undefined();
  }
  JsNarrowNumericReader reader("Sheet.addThreadedComment");
  if (!reader.require_object(comment, "comment")) {
    return emscripten::val::undefined();
  }
  // An omitted id and an omitted `created` are filled in by the engine.
  std::string id_store;
  std::string created_store;
  const char* const id = reader.optional_string(comment, "id", id_store, "comment.id");
  const std::string person_id = reader.required_string(comment, "personId", "comment.personId");
  const char* const created = reader.optional_string(comment, "created", created_store, "comment.created");
  const std::string text = reader.required_string(comment, "text", "comment.text");
  // An omitted or null parentId is NULL, which opens a thread.
  std::string parent_store;
  const char* parent_id = reader.optional_string(comment, "parentId", parent_store, "comment.parentId");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  MentionStore mentions;
  pull_mentions(reader.value(comment, "mentions", "comment.mentions"), mentions, reader);
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  fm_threaded_comment_t c = FM_STRUCT_INIT(fm_threaded_comment_t);
  c.id = id;
  c.row = reader.u32(comment, "row", 0U, "comment.row");
  c.col = reader.u32(comment, "col", 0U, "comment.col");
  c.done = reader.boolean(comment, "done", false, "comment.done") ? 1 : 0;
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  c.person_id = person_id.c_str();
  c.created = created;
  c.text = text.c_str();
  c.parent_id = parent_id;
  c.mentions = mentions.items.empty() ? nullptr : mentions.items.data();
  c.mentions_count = static_cast<uint32_t>(mentions.items.size());
  const char* out_id = nullptr;
  if (!succeeded(fm_sheet_add_threaded_comment(handle_, sheet, FM_TEXT_OFFSET_UNIT_UTF16, &c, &out_id))) {
    return emscripten::val::undefined();
  }
  return emscripten::val(string_from_cstr(out_id));
}

void JsWorkbook::editThreadedComment(uint32_t sheet, const std::string& id, emscripten::val patch) {
  if (!live()) {
    return;
  }
  JsNarrowNumericReader reader("Sheet.updateThreadedComment");
  fm_threaded_comment_patch_t out = FM_STRUCT_INIT(fm_threaded_comment_patch_t);
  std::string text;
  js_patch_string(reader, patch, "text", "patch.text", false, text, &out.text_op, &out.text);
  MentionStore store;
  const emscripten::val mentions = reader.value(patch, "mentions", "patch.mentions");
  if (reader.ok() && js_patch_key(reader, mentions, "patch.mentions", false) == JsPatchKey::kSet) {
    out.mentions_op = FM_PATCH_OP_SET;
    pull_mentions(mentions, store, reader);
  }
  js_patch_flag(reader, patch, "done", "patch.done", &out.done_op, &out.done);
  if (!reader.ok()) {
    return;
  }
  out.mentions = store.items.empty() ? nullptr : store.items.data();
  out.mentions_count = static_cast<uint32_t>(store.items.size());
  succeeded(fm_sheet_update_threaded_comment(handle_, sheet, id.c_str(), FM_TEXT_OFFSET_UNIT_UTF16, &out));
}

void JsWorkbook::removeThreadedComment(uint32_t sheet, const std::string& id) {
  succeeded(handle_ != nullptr ? fm_sheet_remove_threaded_comment(handle_, sheet, id.c_str()) : kBindingInvalidHandle);
}

emscripten::val JsWorkbook::getPersons() const {
  return js_list_or_undefined(handle_, 0U, &person_count, &person_item);
}

emscripten::val JsWorkbook::addPerson(emscripten::val person) {
  if (!live()) {
    return emscripten::val::undefined();
  }
  JsNarrowNumericReader reader("Workbook.addPerson");
  if (!reader.require_object(person, "person")) {
    return emscripten::val::undefined();
  }
  // An omitted `id` reaches C as `NULL`, which generates one; an omitted or
  // `null` `userId` / `providerId` is absent.
  std::string text[3];
  fm_person_t p = FM_STRUCT_INIT(fm_person_t);
  p.id = reader.optional_string(person, "id", text[0], "person.id");
  const std::string display_name = reader.required_string(person, "displayName", "person.displayName");
  p.user_id = reader.optional_string(person, "userId", text[1], "person.userId");
  p.provider_id = reader.optional_string(person, "providerId", text[2], "person.providerId");
  if (!reader.ok()) {
    return emscripten::val::undefined();
  }
  p.display_name = display_name.c_str();
  const char* out_id = nullptr;
  if (!succeeded(fm_workbook_add_person(handle_, &p, &out_id))) {
    return emscripten::val::undefined();
  }
  return emscripten::val(string_from_cstr(out_id));
}

void JsWorkbook::removePerson(const std::string& id) {
  succeeded(handle_ != nullptr ? fm_workbook_remove_person(handle_, id.c_str()) : kBindingInvalidHandle);
}

emscripten::val JsWorkbook::getPerson(const std::string& id) const {
  fm_person_t p = FM_STRUCT_INIT(fm_person_t);
  int32_t present = 0;
  const fm_status_t rc =
      handle_ != nullptr ? fm_workbook_get_person(handle_, id.c_str(), &present, &p) : kBindingInvalidHandle;
  return optional_or_null(rc, present, [&] { return person_to_val(p); });
}

emscripten::val JsWorkbook::getThreadedComment(uint32_t sheet, const std::string& id) const {
  fm_threaded_comment_t c = FM_STRUCT_INIT(fm_threaded_comment_t);
  int32_t present = 0;
  const fm_status_t rc = handle_ != nullptr ? fm_sheet_get_threaded_comment(handle_, sheet, id.c_str(), &present, &c)
                                            : kBindingInvalidHandle;
  return optional_or_null(rc, present, [&] { return threaded_comment_to_val(c); });
}

}  // namespace parts
}  // namespace wasm
}  // namespace formulon
