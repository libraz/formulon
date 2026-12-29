//
// C ABI - threaded comments (threads, replies, mentions) and the workbook
// person list they name.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "sheet.h"
#include "threaded_comment.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_ops;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::code_points_to_utf16_units;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::store_cstr_or_null;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::utf16_units_to_code_points;

namespace {

// Copies `count` caller mentions into the model shape, taking the code-point
// pair when `by_code_point`; a span ending before it starts is refused, and so is an empty person or mention id. A
// `NULL` mention id is left for the engine to generate. `path` names the array.
fm_status_t mentions_from_fm(const fm_mention_t* mentions, uint32_t count, const std::string& path, bool by_code_point,
                             std::vector<formulon::Mention>* out) {
  if (mentions == nullptr && count != 0U) {
    return null_field(path);
  }
  for (uint32_t i = 0; i < count; ++i) {
    if (auto rc = check_utf8({mentions[i].person_id, mentions[i].mention_id}); rc != 0) {
      return rc;
    }
    if (mentions[i].person_id != nullptr && mentions[i].person_id[0] == '\0') {
      const std::string field = member_path(element_path(path, i), "person_id");
      return invalid_argument_at(field, " must not be empty", "field=" + field);
    }
    if (mentions[i].mention_id != nullptr && mentions[i].mention_id[0] == '\0') {
      const std::string field = member_path(element_path(path, i), "mention_id");
      return invalid_argument_at(field, " must not be empty", "field=" + field);
    }
    const std::uint32_t start = by_code_point ? mentions[i].start_cp : mentions[i].start;
    const std::uint32_t end = by_code_point ? mentions[i].end_cp : mentions[i].end;
    if (end < start) {
      const std::string span = element_path(path, i);
      return invalid_argument_at(member_path(span, "end"), " must not be before start",
                                 span + " start=" + std::to_string(start) + " end=" + std::to_string(end));
    }
    formulon::Mention m;
    m.person_id = text_or_empty(mentions[i].person_id);
    m.mention_id = text_or_empty(mentions[i].mention_id);
    m.start = start;
    m.length = end - start;
    out->push_back(std::move(m));
  }
  return 0;
}

// Re-expresses mentions given as code-point spans over `text` in UTF-16 units.
void mentions_to_utf16(std::string_view text, std::vector<formulon::Mention>* mentions) {
  for (formulon::Mention& m : *mentions) {
    const std::uint32_t start = code_points_to_utf16_units(text, m.start);
    const std::uint32_t end = code_points_to_utf16_units(text, m.start + m.length);
    m.start = start;
    m.length = end - start;
  }
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_threaded_comment_count(const fm_workbook_t* wb, size_t sheet_index,
                                                           size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().sheet(sheet_index).threaded_comments().size();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_threaded_comment_at(const fm_workbook_t* wb, size_t sheet_index, size_t idx,
                                                        fm_threaded_comment_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& list = wb->workbook().sheet(sheet_index).threaded_comments();
  if (auto rc = check_index(idx, list.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::ThreadedComment& c = list[idx];
  auto& read_scratch = fresh_read_scratch(wb);
  auto& mention_arena = fresh_arena(wb, &fm_workbook_t::mention_scratch);
  std::vector<fm_mention_t> mentions;
  mentions.reserve(c.mentions.size());
  for (const formulon::Mention& m : c.mentions) {
    mentions.push_back(fm_mention_t{store_cstr(read_scratch, m.person_id), store_cstr(read_scratch, m.mention_id),
                                    m.start, m.start + m.length, utf16_units_to_code_points(c.text, m.start),
                                    utf16_units_to_code_points(c.text, m.start + m.length)});
  }
  reset_record(out);
  out->id = store_cstr(read_scratch, c.id);
  out->row = c.row;
  out->col = c.col;
  out->person_id = store_cstr(read_scratch, c.person_id);
  out->created = store_cstr_or_null(read_scratch, c.created);
  out->text = store_cstr(read_scratch, c.text);
  out->parent_id = store_cstr_or_null(read_scratch, c.parent_id);
  out->done = c.done ? 1 : 0;
  out->mentions_count = static_cast<uint32_t>(mentions.size());
  out->mentions = mention_arena.adopt(std::move(mentions));
  return 0;
}

extern "C" fm_status_t fm_sheet_get_threaded_comment(const fm_workbook_t* wb, size_t sheet_index, const char* id,
                                                     int32_t* out_present, fm_threaded_comment_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {id, out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  const auto& list = wb->workbook().sheet(sheet_index).threaded_comments();
  const std::size_t idx = formulon::find_threaded_comment(list, id);
  if (idx == list.size()) {
    return 0;
  }
  *out_present = 1;
  return fm_sheet_get_threaded_comment_at(wb, sheet_index, idx, out);
}

extern "C" fm_status_t fm_sheet_add_threaded_comment(fm_workbook_t* wb, size_t sheet_index, int32_t offset_unit,
                                                     const fm_threaded_comment_t* comment, const char** out_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (comment == nullptr || out_id == nullptr) {
    return null_argument(comment == nullptr ? "comment" : "out_id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc =
          check_enum_domain(offset_unit, FM_TEXT_OFFSET_UNIT_UTF16, FM_TEXT_OFFSET_UNIT_CODE_POINT, "offset_unit");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*comment); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({comment->id, comment->person_id, comment->created, comment->text, comment->parent_id});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(comment->done, "comment.done"); rc != 0) {
    return rc;
  }
  // NULL opens a thread; an empty parent id names nothing.
  if (comment->parent_id != nullptr && comment->parent_id[0] == '\0') {
    return empty_field("comment.parent_id");
  }
  if (comment->id != nullptr && comment->id[0] == '\0') {
    return empty_field("comment.id");
  }
  if (comment->created != nullptr && comment->created[0] == '\0') {
    return empty_field("comment.created");
  }
  formulon::ThreadedComment model;
  if (auto rc = mentions_from_fm(comment->mentions, comment->mentions_count, "comment.mentions",
                                 offset_unit == FM_TEXT_OFFSET_UNIT_CODE_POINT, &model.mentions);
      rc != 0) {
    return rc;
  }
  if (offset_unit == FM_TEXT_OFFSET_UNIT_CODE_POINT) {
    mentions_to_utf16(text_or_empty(comment->text), &model.mentions);
  }
  if (comment->parent_id != nullptr) {
    const auto& list = wb->workbook().sheet(sheet_index).threaded_comments();
    if (formulon::find_threaded_comment(list, comment->parent_id) == list.size()) {
      return not_found("no threaded comment has that id", quoted_context("parent_id", comment->parent_id));
    }
  }
  model.id = text_or_empty(comment->id);
  model.row = comment->row;
  model.col = comment->col;
  model.person_id = text_or_empty(comment->person_id);
  model.created = text_or_empty(comment->created);
  model.text = text_or_empty(comment->text);
  model.parent_id = text_or_empty(comment->parent_id);
  model.done = comment->done != 0;
  ASSIGN_OR_RETURN_WITH(auto added, wb->workbook().add_threaded_comment(sheet_index, std::move(model)), set_last_error);
  *out_id = formulon::c_api::parts::publish_scratch(wb, std::move(added));
  return 0;
}

extern "C" fm_status_t fm_sheet_update_threaded_comment(fm_workbook_t* wb, size_t sheet_index, const char* id,
                                                        int32_t offset_unit, const fm_threaded_comment_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr) {
    return null_argument("id");
  }
  if (patch == nullptr) {
    return null_argument("patch");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc =
          check_enum_domain(offset_unit, FM_TEXT_OFFSET_UNIT_UTF16, FM_TEXT_OFFSET_UNIT_CODE_POINT, "offset_unit");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  // No field can be cleared; the whole patch is checked before anything is written.
  if (auto rc = check_patch_ops(
          {{patch->text_op, "text", false}, {patch->mentions_op, "mentions", false}, {patch->done_op, "done", false}});
      rc != 0) {
    return rc;
  }
  const bool set_text = patch->text_op == FM_PATCH_OP_SET;
  const bool set_mentions = patch->mentions_op == FM_PATCH_OP_SET;
  const bool set_done = patch->done_op == FM_PATCH_OP_SET;
  if (set_text && patch->text == nullptr) {
    return null_field("text");
  }
  if (auto rc = check_utf8({id, set_text ? patch->text : nullptr}); rc != 0) {
    return rc;
  }
  if (set_done) {
    if (auto rc = check_flag(patch->done, "done"); rc != 0) {
      return rc;
    }
  }
  std::vector<formulon::Mention> mentions;
  if (set_mentions) {
    if (patch->mentions == nullptr && patch->mentions_count != 0U) {
      return null_field("mentions");
    }
    if (auto rc = mentions_from_fm(patch->mentions, patch->mentions_count, "mentions",
                                   offset_unit == FM_TEXT_OFFSET_UNIT_CODE_POINT, &mentions);
        rc != 0) {
      return rc;
    }
  }
  formulon::Workbook& book = wb->workbook();
  const auto& comments = book.sheet(sheet_index).threaded_comments();
  const std::size_t index = formulon::find_threaded_comment(comments, id);
  if (index == comments.size()) {
    return not_found("no threaded comment has that id", quoted_context("id", id));
  }
  if (set_done && !comments[index].parent_id.empty()) {
    return invalid_argument("done must not be set on a reply", quoted_context("id", id));
  }
  if (set_text || set_mentions) {
    std::string text = set_text ? std::string(patch->text) : comments[index].text;
    if (!set_mentions) {
      mentions = comments[index].mentions;
    } else if (offset_unit == FM_TEXT_OFFSET_UNIT_CODE_POINT) {
      mentions_to_utf16(text, &mentions);
    }
    if (auto rc = finish_status(book.edit_threaded_comment(sheet_index, id, std::move(text), std::move(mentions)));
        rc != 0) {
      return rc;
    }
  }
  if (set_done) {
    return finish_status(book.set_thread_resolved(sheet_index, id, patch->done != 0));
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_remove_threaded_comment(fm_workbook_t* wb, size_t sheet_index, const char* id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr) {
    return null_argument("id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const auto& comments = wb->workbook().sheet(sheet_index).threaded_comments();
  if (formulon::find_threaded_comment(comments, id) == comments.size()) {
    return not_found("no threaded comment has that id", quoted_context("id", id));
  }
  return finish_status(wb->workbook().remove_threaded_comment(sheet_index, id));
}

extern "C" fm_status_t fm_workbook_get_person_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().persons().size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_person_at(const fm_workbook_t* wb, size_t idx, fm_person_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& persons = wb->workbook().persons();
  if (auto rc = check_index(idx, persons.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::Person& p = persons[idx];
  auto& read_scratch = fresh_read_scratch(wb);
  fresh_arena(wb, &fm_workbook_t::mention_scratch);
  out->id = store_cstr(read_scratch, p.id);
  out->display_name = store_cstr(read_scratch, p.display_name);
  out->user_id = store_cstr_or_null(read_scratch, p.user_id);
  out->provider_id = store_cstr_or_null(read_scratch, p.provider_id);
  return 0;
}

extern "C" fm_status_t fm_workbook_get_person(const fm_workbook_t* wb, const char* id, int32_t* out_present,
                                              fm_person_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {id, out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  const auto& persons = wb->workbook().persons();
  for (std::size_t i = 0; i < persons.size(); ++i) {
    if (formulon::strings::case_insensitive_eq(persons[i].id, id)) {
      *out_present = 1;
      return fm_workbook_get_person_at(wb, i, out);
    }
  }
  return 0;
}

extern "C" fm_status_t fm_workbook_add_person(fm_workbook_t* wb, const fm_person_t* person,
                                              const char** out_person_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {person, out_person_id}); rc != 0) {
    return rc;
  }
  *out_person_id = nullptr;
  if (auto rc = check_record_size(*person); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({person->id, person->display_name, person->user_id, person->provider_id}); rc != 0) {
    return rc;
  }
  if (person->id != nullptr && person->id[0] == '\0') {
    return empty_field("person.id");
  }
  if (person->provider_id != nullptr && person->provider_id[0] == '\0') {
    return empty_field("person.provider_id");
  }
  formulon::Person model;
  model.id = text_or_empty(person->id);
  model.display_name = text_or_empty(person->display_name);
  model.user_id = text_or_empty(person->user_id);
  model.provider_id = text_or_empty(person->provider_id);
  RETURN_IF_ERROR_WITH(wb->workbook().add_person(std::move(model)), set_last_error);
  *out_person_id = formulon::c_api::parts::publish_scratch(wb, std::string(wb->workbook().persons().back().id));
  return 0;
}

extern "C" fm_status_t fm_workbook_remove_person(fm_workbook_t* wb, const char* id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {id}); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const auto& people = wb->workbook().persons();
  if (std::none_of(people.begin(), people.end(),
                   [&](const formulon::Person& p) { return formulon::strings::case_insensitive_eq(p.id, id); })) {
    return not_found("no person has that id", quoted_context("id", id));
  }
  return finish_status(wb->workbook().remove_person(id));
}
